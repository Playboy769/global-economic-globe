'use strict';
// 事件連結本的資料層。零 npm 依賴：node:sqlite（Node 22.13 起內建，Dockerfile 因此釘
// node:24-alpine），寫到 Railway volume 掛載點 /data —— 與 gaoye-mock-exam、cosmetics-codex
// 同一套家法。本地開發用 LINKBOOK_DATA_DIR 導到專案內的 .localdata/（已進 .gitignore），
// 否則 /data 在 Windows 會解析成 C:\data。
//
// 資料模型：公司、論點、事件三張主表，加三張關聯表
//   event_companies  事件 ↔ 公司（多對多）
//   event_theses     事件 ↔ 論點（多對多）
//   event_links      前因事件 → 後續事件（有方向）
// 前端一次拿全部資料（GET /api/all），量級是個人筆記，幾千筆內都不必分頁。

const fs = require('fs');
const path = require('path');
const crypto = require('crypto');
const { DatabaseSync } = require('node:sqlite');
const images = require('./images');

const DATA_DIR = process.env.LINKBOOK_DATA_DIR || '/data';
const DB_PATH = process.env.LINKBOOK_DB_PATH || path.join(DATA_DIR, 'linkbook.db');

const ENUMS = {
  type: ['月營收', '財報', '法說會', '新聞', '總經數據', '其他'],
  status: ['等待資料', '待驗證', '已結案'],
  importance: ['高', '中', '低'],
  result: ['符合', '部分符合', '不符合'],
  expectation: ['偏多', '中性', '偏空'],
  confidence: ['高', '中', '低'],
  market: ['台股', '美股', '其他'],
  thesis_status: ['觀察中', '成立', '動搖', '失效'],
  // 方向可多選（利多＋利空並存），存成逗號字串；空值＝中性。
  direction: ['利多', '利空'],
};

const EVENT_FIELDS = ['title', 'caption', 'type', 'status', 'importance', 'event_date', 'release_date',
  'rumor', 'actual', 'result', 'source_url', 'expectation', 'confidence', 'notes', 'direction', 'block'];
const COMPANY_FIELDS = ['name', 'ticker', 'market', 'industry', 'notes'];
const THESIS_FIELDS = ['title', 'status', 'notes'];

let db = null;

function open() {
  if (db) return db;
  const dir = path.dirname(DB_PATH);
  // 真正掛上的 Railway volume 在行程啟動前就已是目錄；走到這裡還不存在，多半是 volume 沒掛。
  if (!fs.existsSync(dir)) {
    console.warn('[store] ' + dir + ' 不存在，建立中；若這是 Railway 環境，請確認 volume 已掛在 '
      + dir + '，否則資料會在下次部署時消失。');
    fs.mkdirSync(dir, { recursive: true });
  }
  db = new DatabaseSync(DB_PATH);
  db.exec('PRAGMA journal_mode = WAL');
  db.exec('PRAGMA foreign_keys = ON');
  db.exec(`
    CREATE TABLE IF NOT EXISTS companies (
      id TEXT PRIMARY KEY, name TEXT NOT NULL, ticker TEXT, market TEXT, industry TEXT,
      notes TEXT, created_at TEXT NOT NULL, updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS theses (
      id TEXT PRIMARY KEY, title TEXT NOT NULL, status TEXT, notes TEXT,
      created_at TEXT NOT NULL, updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS events (
      id TEXT PRIMARY KEY, title TEXT NOT NULL, caption TEXT, type TEXT, status TEXT NOT NULL DEFAULT '等待資料',
      importance TEXT, event_date TEXT, release_date TEXT, rumor TEXT, actual TEXT, result TEXT,
      source_url TEXT, expectation TEXT, confidence TEXT, notes TEXT,
      created_at TEXT NOT NULL, updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS event_companies (
      event_id TEXT NOT NULL REFERENCES events(id) ON DELETE CASCADE,
      company_id TEXT NOT NULL REFERENCES companies(id) ON DELETE CASCADE,
      PRIMARY KEY (event_id, company_id)
    );
    CREATE TABLE IF NOT EXISTS event_theses (
      event_id TEXT NOT NULL REFERENCES events(id) ON DELETE CASCADE,
      thesis_id TEXT NOT NULL REFERENCES theses(id) ON DELETE CASCADE,
      PRIMARY KEY (event_id, thesis_id)
    );
    CREATE TABLE IF NOT EXISTS event_links (
      from_id TEXT NOT NULL REFERENCES events(id) ON DELETE CASCADE,
      to_id TEXT NOT NULL REFERENCES events(id) ON DELETE CASCADE,
      PRIMARY KEY (from_id, to_id), CHECK (from_id <> to_id)
    );
  `);
  // 2026-12-10 新增 caption（標題下方的一行說明）。CREATE TABLE IF NOT EXISTS 不會改既有表，
  // 舊資料庫要自己補欄位。
  if (!db.prepare('PRAGMA table_info(events)').all().some(c => c.name === 'caption')) {
    db.exec('ALTER TABLE events ADD COLUMN caption TEXT');
  }
  // 2026-12-13 新增 direction（利多／利空，可多選；空值＝中性）。既有事件一律留空＝中性。
  if (!db.prepare('PRAGMA table_info(events)').all().some(c => c.name === 'direction')) {
    db.exec('ALTER TABLE events ADD COLUMN direction TEXT');
  }
  // 2026-12-13 新增 block（自訂區塊名稱，例如「洗拿」）。有值的事件在時間軸上獨立成段，
  // 不再出現在利多／利空／中性段；空值照舊依方向分段。
  if (!db.prepare('PRAGMA table_info(events)').all().some(c => c.name === 'block')) {
    db.exec('ALTER TABLE events ADD COLUMN block TEXT');
  }
  // 2026-12-23 新增 deleted_at（垃圾桶：有值＝在垃圾桶裡，可還原）與 blocks（區塊清單，
  // 讓沒有事件的區塊也能存在、可排序）。events.block 仍存區塊「名稱」，寫入事件時沒見過的
  // 名稱會自動建成區塊，所以直接打 API 填 block 的舊用法不變。
  if (!db.prepare('PRAGMA table_info(events)').all().some(c => c.name === 'deleted_at')) {
    db.exec('ALTER TABLE events ADD COLUMN deleted_at TEXT');
  }
  db.exec('CREATE TABLE IF NOT EXISTS blocks (id TEXT PRIMARY KEY, name TEXT NOT NULL UNIQUE, position INTEGER NOT NULL, created_at TEXT NOT NULL)');
  images.init(db);
  syncBlocks();
  seedIfEmpty();
  return db;
}

function now() { return new Date().toISOString(); }
function newId(prefix) { return prefix + '_' + crypto.randomBytes(6).toString('hex'); }
function isoDay(d) { return d.toISOString().slice(0, 10); }

// 第一次啟動放一筆範例（使用者決定），之後以資料庫為準，不再覆蓋。
function seedIfEmpty() {
  const n = db.prepare('SELECT COUNT(*) AS n FROM events').get().n
    + db.prepare('SELECT COUNT(*) AS n FROM companies').get().n;
  if (n > 0) return;
  const today = new Date();
  const later = new Date(today.getTime() + 10 * 86400000);
  const c = createCompany({ name: '範例公司', ticker: '0000', market: '台股', industry: '（範例，可刪除）' });
  const t = createThesis({ title: '範例論點：範例公司需求放緩', status: '觀察中',
    notes: '（範例，可刪除）把支持或推翻這個論點的事件連到這裡。' });
  createEvent({
    title: '範例公司 11 月營收', caption: '新聞稱 Rev MoM 僅 +3%，等公司公告驗證', type: '月營收', status: '等待資料', importance: '中',
    event_date: isoDay(today), release_date: isoDay(later), rumor: 'MoM +3%',
    expectation: '偏空', confidence: '低',
    notes: TEMPLATES['月營收'],
    company_ids: [c.id], thesis_ids: [t.id],
  });
}

// 依事件類型的筆記範本，新增事件時前端會帶入（與 Notion 版同一套）。
const TEMPLATES = {
  '月營收': '看到什麼\n（來源說了什麼數字、是公司公告還是媒體轉述）\n\n資料公布後要檢查\n[ ] 當月營收、MoM、YoY\n[ ] 累計營收與年增\n[ ] 與傳聞值差多少\n[ ] 是否支持法說會給的下季展望\n\n結論\n',
  '財報': '看到什麼\n（市場預期或傳聞：營收、EPS、毛利率）\n\n資料公布後要檢查\n[ ] 營收 vs 共識\n[ ] EPS vs 共識\n[ ] 毛利率、營益率方向\n[ ] 財測是否調整\n\n結論\n',
  '法說會': '管理層說了什麼\n（展望、產能、客戶需求的關鍵說法）\n\n沒說什麼\n（迴避的問題、不揭露的數字）\n\n要用什麼資料驗證\n[ ] 下幾個月的月營收\n[ ] 下一季財報\n[ ] 上下游公司的說法\n\n結論\n',
  '新聞': '新聞重點\n（一句話摘要）\n\n可信度\n消息來源：\n是否有第二個來源佐證：\n\n什麼資料公布可以證實或推翻\n[ ] \n\n結論\n',
  '總經數據': '看到什麼\n（市場預期值、前值）\n\n公布後要檢查\n[ ] 實際值 vs 預期\n[ ] 前值是否修正\n[ ] 對持股或論點的影響\n\n結論\n',
  '其他': '看到什麼\n\n要等什麼資料\n[ ] \n\n結論\n',
};

// ── 驗證 ──
function clean(obj, fields) {
  const out = {};
  for (const f of fields) {
    if (!(f in obj)) continue;
    let v = obj[f];
    if (v === undefined) continue;
    if (v === null || v === '') { out[f] = null; continue; }
    v = String(v);
    if (v.length > 20000) v = v.slice(0, 20000);
    out[f] = v;
  }
  return out;
}

function checkEnum(o, field, list) {
  if (o[field] != null && !list.includes(o[field])) throw badInput(field + ' 不是有效值');
}
function checkDate(o, field) {
  if (o[field] != null && !/^\d{4}-\d{2}-\d{2}$/.test(o[field])) throw badInput(field + ' 日期格式應為 YYYY-MM-DD');
}
function badInput(msg) { const e = new Error(msg); e.status = 400; return e; }

function validateEvent(o, isCreate) {
  if (isCreate && !o.title) throw badInput('事件名稱必填');
  if ('title' in o && !o.title) throw badInput('事件名稱不可空白');
  checkEnum(o, 'type', ENUMS.type);
  checkEnum(o, 'status', ENUMS.status);
  checkEnum(o, 'importance', ENUMS.importance);
  checkEnum(o, 'result', ENUMS.result);
  checkEnum(o, 'expectation', ENUMS.expectation);
  checkEnum(o, 'confidence', ENUMS.confidence);
  checkDate(o, 'event_date');
  checkDate(o, 'release_date');
  if (o.block != null) {
    o.block = String(o.block).trim().slice(0, 40) || null;
  }
  if (o.direction != null) {
    // 接受陣列或逗號字串，正規化成固定順序的「利多,利空」子集合；全空就存 null（中性）。
    const parts = String(o.direction).split(/[,，、]/).map(x => x.trim()).filter(Boolean);
    for (const x of parts) if (!ENUMS.direction.includes(x)) throw badInput('direction 不是有效值');
    o.direction = ENUMS.direction.filter(x => parts.includes(x)).join(',') || null;
  }
  if (o.source_url != null && !/^https?:\/\//i.test(o.source_url)) throw badInput('來源連結需以 http(s):// 開頭');
}

function ids(list) {
  if (!Array.isArray(list)) return null;
  return [...new Set(list.map(String).filter(Boolean))];
}

// ── 區塊 ──
function ensureBlock(name) {
  const had = db.prepare('SELECT id FROM blocks WHERE name = ?').get(name);
  if (had) return had.id;
  const id = newId('bk');
  const pos = db.prepare('SELECT COALESCE(MAX(position), 0) + 1 AS p FROM blocks').get().p;
  db.prepare('INSERT INTO blocks (id, name, position, created_at) VALUES (?, ?, ?, ?)').run(id, name, pos, now());
  return id;
}
// 把事件上用到、但清單裡還沒有的區塊名稱補進 blocks（首次遷移、匯入舊檔時用）。
function syncBlocks() {
  db.prepare('SELECT DISTINCT block FROM events WHERE block IS NOT NULL AND block NOT IN (SELECT name FROM blocks)').all()
    .map(r => r.block).sort((a, b) => a.localeCompare(b, 'zh-Hant')).forEach(ensureBlock);
}
function blockName(body) {
  const name = String(body && body.name || '').trim().slice(0, 40);
  if (!name) throw badInput('區塊名稱必填');
  return name;
}
function createBlock(body) {
  open();
  const name = blockName(body);
  if (db.prepare('SELECT 1 FROM blocks WHERE name = ?').get(name)) throw badInput('已經有「' + name + '」這個區塊');
  return { id: ensureBlock(name) };
}
function getBlock(id) {
  const b = db.prepare('SELECT * FROM blocks WHERE id = ?').get(id);
  if (!b) { const e = new Error('找不到區塊'); e.status = 404; throw e; }
  return b;
}
function updateBlock(id, body) {
  open();
  const name = blockName(body), old = getBlock(id);
  if (db.prepare('SELECT 1 FROM blocks WHERE name = ? AND id <> ?').get(name, id)) throw badInput('已經有「' + name + '」這個區塊');
  return tx(() => {
    db.prepare('UPDATE blocks SET name = ? WHERE id = ?').run(name, id);
    db.prepare('UPDATE events SET block = ? WHERE block = ?').run(name, old.name);
    return { id };
  });
}
// 刪區塊只清掉事件上的區塊名稱，事件本身保留，回到利多／利空／中性段。
function removeBlock(id) {
  open();
  const old = getBlock(id);
  return tx(() => {
    db.prepare('UPDATE events SET block = NULL WHERE block = ?').run(old.name);
    db.prepare('DELETE FROM blocks WHERE id = ?').run(id);
    return { ok: true };
  });
}
function orderBlocks(body) {
  open();
  const list = ids(body && body.ids);
  if (!list) throw badInput('缺少 ids');
  return tx(() => {
    const st = db.prepare('UPDATE blocks SET position = ? WHERE id = ?');
    list.forEach((id, i) => st.run(i + 1, id));
    return { ok: true };
  });
}

// ── 批次（事件） ──
// action：trash 移到垃圾桶｜restore 還原｜purge 永久刪除（只刪已在垃圾桶的）｜update 改區塊／狀態／方向
function batchEvents(body) {
  open();
  const list = ids(body && body.ids);
  if (!list || !list.length) throw badInput('沒有選取事件');
  let run;
  if (body.action === 'trash') {
    const st = db.prepare('UPDATE events SET deleted_at = ? WHERE id = ? AND deleted_at IS NULL'), t = now();
    run = id => st.run(t, id);
  } else if (body.action === 'restore') {
    const st = db.prepare('UPDATE events SET deleted_at = NULL WHERE id = ? AND deleted_at IS NOT NULL');
    run = id => st.run(id);
  } else if (body.action === 'purge') {
    const st = db.prepare('DELETE FROM events WHERE id = ? AND deleted_at IS NOT NULL');
    run = id => { const r = st.run(id); if (r.changes) images.dropFor(db, id); return r; };
  } else if (body.action === 'update') {
    const data = clean(body.patch || {}, ['block', 'status', 'direction']);
    validateEvent(data, false);
    const keys = Object.keys(data);
    if (!keys.length) throw badInput('沒有要修改的欄位');
    if ('status' in data && !data.status) throw badInput('狀態不可空白');
    const st = db.prepare('UPDATE events SET ' + keys.map(k => k + ' = ?').join(', ') + ', updated_at = ? WHERE id = ? AND deleted_at IS NULL'), t = now();
    run = id => st.run(...keys.map(k => data[k]), t, id);
    return tx(() => { if (data.block) ensureBlock(data.block); return { count: list.reduce((n, id) => n + Number(run(id).changes), 0) }; });
  } else throw badInput('action 不是有效值');
  return tx(() => ({ count: list.reduce((n, id) => n + Number(run(id).changes), 0) }));
}

// ── 寫入 ──
function tx(fn) {
  db.exec('BEGIN');
  try { const r = fn(); db.exec('COMMIT'); return r; }
  catch (e) { db.exec('ROLLBACK'); throw e; }
}

function setRelations(eventId, body) {
  const comp = ids(body.company_ids);
  if (comp) {
    db.prepare('DELETE FROM event_companies WHERE event_id = ?').run(eventId);
    const ins = db.prepare('INSERT OR IGNORE INTO event_companies (event_id, company_id) SELECT ?, id FROM companies WHERE id = ?');
    for (const c of comp) ins.run(eventId, c);
  }
  const th = ids(body.thesis_ids);
  if (th) {
    db.prepare('DELETE FROM event_theses WHERE event_id = ?').run(eventId);
    const ins = db.prepare('INSERT OR IGNORE INTO event_theses (event_id, thesis_id) SELECT ?, id FROM theses WHERE id = ?');
    for (const t of th) ins.run(eventId, t);
  }
  const causes = ids(body.cause_ids);
  if (causes) {
    // 編輯畫面看不到垃圾桶裡的事件，存檔時保留與它們的連結，還原後才接得回來。
    db.prepare('DELETE FROM event_links WHERE to_id = ? AND from_id NOT IN (SELECT id FROM events WHERE deleted_at IS NOT NULL)').run(eventId);
    const ins = db.prepare('INSERT OR IGNORE INTO event_links (from_id, to_id) SELECT id, ? FROM events WHERE id = ? AND id <> ?');
    for (const c of causes) ins.run(eventId, c, eventId);
  }
  const effects = ids(body.effect_ids);
  if (effects) {
    db.prepare('DELETE FROM event_links WHERE from_id = ? AND to_id NOT IN (SELECT id FROM events WHERE deleted_at IS NOT NULL)').run(eventId);
    const ins = db.prepare('INSERT OR IGNORE INTO event_links (from_id, to_id) SELECT ?, id FROM events WHERE id = ? AND id <> ?');
    for (const c of effects) ins.run(eventId, c, eventId);
  }
}

function insertRow(table, id, data) {
  const t = now();
  const cols = ['id', ...Object.keys(data), 'created_at', 'updated_at'];
  const vals = [id, ...Object.values(data), t, t];
  db.prepare('INSERT INTO ' + table + ' (' + cols.join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')').run(...vals);
}

function updateRow(table, id, data) {
  const keys = Object.keys(data);
  const set = keys.map(k => k + ' = ?').concat('updated_at = ?').join(', ');
  const r = db.prepare('UPDATE ' + table + ' SET ' + set + ' WHERE id = ?').run(...keys.map(k => data[k]), now(), id);
  if (r.changes === 0) { const e = new Error('找不到資料'); e.status = 404; throw e; }
}

function createEvent(body) {
  open();
  const data = clean(body, EVENT_FIELDS);
  if (!data.status) data.status = '等待資料';
  validateEvent(data, true);
  const id = newId('ev');
  return tx(() => { if (data.block) ensureBlock(data.block); insertRow('events', id, data); setRelations(id, body); return { id }; });
}

function updateEvent(id, body) {
  open();
  const data = clean(body, EVENT_FIELDS);
  validateEvent(data, false);
  if ('status' in data && !data.status) throw badInput('狀態不可空白');
  return tx(() => {
    if (data.block) ensureBlock(data.block);
    if (Object.keys(data).length) updateRow('events', id, data);
    else if (!db.prepare('SELECT 1 FROM events WHERE id = ?').get(id)) { const e = new Error('找不到資料'); e.status = 404; throw e; }
    setRelations(id, body);
    return { id };
  });
}

function createCompany(body) {
  open();
  const data = clean(body, COMPANY_FIELDS);
  if (!data.name) throw badInput('公司名稱必填');
  checkEnum(data, 'market', ENUMS.market);
  const id = newId('co');
  insertRow('companies', id, data);
  return { id };
}
function updateCompany(id, body) {
  open();
  const data = clean(body, COMPANY_FIELDS);
  if ('name' in data && !data.name) throw badInput('公司名稱不可空白');
  checkEnum(data, 'market', ENUMS.market);
  updateRow('companies', id, data);
  return { id };
}

function createThesis(body) {
  open();
  const data = clean(body, THESIS_FIELDS);
  if (!data.title) throw badInput('論點名稱必填');
  checkEnum(data, 'status', ENUMS.thesis_status);
  const id = newId('th');
  insertRow('theses', id, data);
  return { id };
}
function updateThesis(id, body) {
  open();
  const data = clean(body, THESIS_FIELDS);
  if ('title' in data && !data.title) throw badInput('論點名稱不可空白');
  checkEnum(data, 'status', ENUMS.thesis_status);
  updateRow('theses', id, data);
  return { id };
}

// 刪除事件＝移到垃圾桶；永久刪除走 batchEvents 的 purge。
function trashEvent(id) {
  if (!batchEvents({ ids: [id], action: 'trash' }).count) { const e = new Error('找不到資料'); e.status = 404; throw e; }
  return { ok: true };
}

function remove(table, id) {
  open();
  const r = db.prepare('DELETE FROM ' + table + ' WHERE id = ?').run(id);
  if (r.changes === 0) { const e = new Error('找不到資料'); e.status = 404; throw e; }
  return { ok: true };
}

// ── 讀取 ──
function rawEvents() {
  const events = db.prepare('SELECT * FROM events ORDER BY COALESCE(release_date, event_date, created_at)').all();
  const byId = {};
  for (const e of events) { e.company_ids = []; e.thesis_ids = []; e.cause_ids = []; e.effect_ids = []; byId[e.id] = e; }
  for (const r of db.prepare('SELECT * FROM event_companies').all()) if (byId[r.event_id]) byId[r.event_id].company_ids.push(r.company_id);
  for (const r of db.prepare('SELECT * FROM event_theses').all()) if (byId[r.event_id]) byId[r.event_id].thesis_ids.push(r.thesis_id);
  for (const r of db.prepare('SELECT * FROM event_links').all()) {
    if (byId[r.to_id]) byId[r.to_id].cause_ids.push(r.from_id);
    if (byId[r.from_id]) byId[r.from_id].effect_ids.push(r.to_id);
  }
  return events;
}
function all() {
  open();
  const raw = rawEvents();
  const events = raw.filter(e => !e.deleted_at), live = new Set(events.map(e => e.id));
  // 附圖只給畫面用（編號與圖說），不進匯出檔
  const pics = images.byEvent(db);
  for (const e of raw) e.images = pics[e.id] || [];
  // 畫面上的前因／後續只列還在的事件
  for (const e of events) { e.cause_ids = e.cause_ids.filter(x => live.has(x)); e.effect_ids = e.effect_ids.filter(x => live.has(x)); }
  return {
    companies: db.prepare('SELECT * FROM companies ORDER BY name').all(),
    theses: db.prepare('SELECT * FROM theses ORDER BY created_at').all(),
    blocks: db.prepare('SELECT * FROM blocks ORDER BY position, created_at').all(),
    events,
    trash: raw.filter(e => e.deleted_at).sort((a, b) => b.deleted_at.localeCompare(a.deleted_at)),
    enums: ENUMS,
    templates: TEMPLATES,
  };
}

// ── 匯出／匯入 ──
function exportAll() {
  const d = all();
  return { app: 'event-linkbook', version: 1, exported_at: now(),
    companies: d.companies, theses: d.theses, blocks: d.blocks,
    events: rawEvents() }; // 含垃圾桶（deleted_at 有值），匯入後照樣在垃圾桶
}

// 匯入＝整份取代（前端會先要求確認）。整個動作在同一個交易裡，失敗就全部回滾。
function importAll(payload) {
  open();
  if (!payload || payload.app !== 'event-linkbook' || !Array.isArray(payload.events)
      || !Array.isArray(payload.companies) || !Array.isArray(payload.theses)) {
    throw badInput('不是事件連結本匯出的檔案');
  }
  return tx(() => {
    db.exec('DELETE FROM event_links; DELETE FROM event_theses; DELETE FROM event_companies; DELETE FROM events; DELETE FROM theses; DELETE FROM companies; DELETE FROM blocks;');
    const keep = (row, fields) => {
      const d = clean(row, fields);
      d.created_at = row.created_at || now();
      d.updated_at = row.updated_at || now();
      return d;
    };
    const insert = (table, id, d) => {
      const cols = ['id', ...Object.keys(d)];
      db.prepare('INSERT INTO ' + table + ' (' + cols.join(',') + ') VALUES (' + cols.map(() => '?').join(',') + ')').run(String(id), ...Object.values(d));
    };
    for (const c of payload.companies) { const d = keep(c, COMPANY_FIELDS); if (!d.name) throw badInput('公司缺名稱'); insert('companies', c.id, d); }
    for (const t of payload.theses) { const d = keep(t, THESIS_FIELDS); if (!d.title) throw badInput('論點缺名稱'); insert('theses', t.id, d); }
    if (Array.isArray(payload.blocks)) for (const b of payload.blocks) ensureBlock(blockName(b)); // 依檔案順序；舊檔沒有這段
    for (const e of payload.events) {
      const d = keep(e, EVENT_FIELDS);
      if (!d.status) d.status = '等待資料';
      validateEvent(d, true);
      if (e.deleted_at) d.deleted_at = String(e.deleted_at);
      insert('events', e.id, d);
    }
    for (const e of payload.events) {
      setRelations(String(e.id), { company_ids: e.company_ids || [], thesis_ids: e.thesis_ids || [], cause_ids: e.cause_ids || [] });
    }
    syncBlocks();
    return { ok: true, companies: payload.companies.length, theses: payload.theses.length, events: payload.events.length };
  });
}

module.exports = {
  DB_PATH, open, all, exportAll, importAll,
  createEvent, updateEvent, createCompany, updateCompany, createThesis, updateThesis,
  createBlock, updateBlock, removeBlock, orderBlocks, batchEvents,
  removeEvent: trashEvent,
  removeCompany: id => remove('companies', id),
  removeThesis: id => remove('theses', id),
};
