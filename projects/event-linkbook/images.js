'use strict';
// 事件附圖（2026-12-24）。圖片直接存進同一個 SQLite（BLOB），跟著 Railway volume 走。
//
// 刻意不設外鍵：匯入 JSON 是「整批刪掉再重建」，設了 ON DELETE CASCADE 圖片會跟著消失，
// 而匯出檔依使用者決定不含圖片。不設外鍵的話，匯入後只要事件 id 還在，圖片就自動接回來。
// 永久刪除事件時由 store.batchEvents 呼叫 dropFor 清掉。
//
// 只收點陣圖並核對檔頭：SVG 可以夾帶腳本，不收。

const crypto = require('crypto');

const MAX_BYTES = 5 * 1024 * 1024, MAX_PER_EVENT = 6, MAX_TOTAL = 300 * 1024 * 1024;

function bad(msg, status) { const e = new Error(msg); e.status = status || 400; return e; }

function sniff(b) {
  if (b.length > 8 && b.subarray(0, 8).equals(Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]))) return 'image/png';
  if (b.length > 3 && b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return 'image/jpeg';
  if (b.length > 12 && b.toString('latin1', 0, 4) === 'RIFF' && b.toString('latin1', 8, 12) === 'WEBP') return 'image/webp';
  if (b.length > 6 && /^GIF8[79]a$/.test(b.toString('latin1', 0, 6))) return 'image/gif';
  return null;
}
const cap = v => String(v == null ? '' : v).trim().slice(0, 200) || null;

function init(db) {
  db.exec('CREATE TABLE IF NOT EXISTS event_images (id TEXT PRIMARY KEY, event_id TEXT NOT NULL, mime TEXT NOT NULL,'
    + ' size INTEGER NOT NULL, caption TEXT, data BLOB NOT NULL, created_at TEXT NOT NULL)');
  db.exec('CREATE INDEX IF NOT EXISTS event_images_event ON event_images(event_id)');
}

// { 事件 id: [{ id, caption }] }，依加入順序；不含圖片本體
function byEvent(db) {
  const out = {};
  for (const r of db.prepare('SELECT id, event_id, caption FROM event_images ORDER BY created_at, rowid').all()) {
    (out[r.event_id] = out[r.event_id] || []).push({ id: r.id, caption: r.caption });
  }
  return out;
}

function add(db, body) {
  const ev = String(body && body.event_id || '');
  if (!db.prepare('SELECT 1 FROM events WHERE id = ?').get(ev)) throw bad('找不到事件', 404);
  const b64 = String(body.data || '').replace(/^data:[^,]*,/, '');
  const buf = Buffer.from(b64, 'base64');
  if (buf.length > MAX_BYTES) throw bad('圖片超過 5 MB', 413);
  const mime = sniff(buf);
  if (!mime) throw bad('只支援 PNG、JPG、WebP、GIF 圖片');
  if (db.prepare('SELECT COUNT(*) AS n FROM event_images WHERE event_id = ?').get(ev).n >= MAX_PER_EVENT) throw bad('一個事件最多 ' + MAX_PER_EVENT + ' 張圖');
  if (db.prepare('SELECT COALESCE(SUM(size), 0) AS n FROM event_images').get().n + buf.length > MAX_TOTAL) throw bad('圖片總量已達上限');
  const id = 'im_' + crypto.randomBytes(6).toString('hex');
  db.prepare('INSERT INTO event_images (id, event_id, mime, size, caption, data, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)')
    .run(id, ev, mime, buf.length, cap(body.caption), buf, new Date().toISOString());
  return { id };
}
function get(db, id) {
  const r = db.prepare('SELECT mime, data FROM event_images WHERE id = ?').get(id);
  if (!r) throw bad('找不到圖片', 404);
  return { mime: r.mime, data: Buffer.from(r.data) };
}
function update(db, id, body) {
  if (!db.prepare('UPDATE event_images SET caption = ? WHERE id = ?').run(cap(body && body.caption), id).changes) throw bad('找不到圖片', 404);
  return { id };
}
function remove(db, id) {
  if (!db.prepare('DELETE FROM event_images WHERE id = ?').run(id).changes) throw bad('找不到圖片', 404);
  return { ok: true };
}
function dropFor(db, eventId) { db.prepare('DELETE FROM event_images WHERE event_id = ?').run(eventId); }

module.exports = { init, byEvent, add, get, update, remove, dropFor };
