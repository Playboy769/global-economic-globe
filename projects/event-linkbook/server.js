'use strict';
// 事件連結本服務。零 npm 依賴，只用 node 內建模組 —— 與本 repo 既有服務的家法一致。
//
// 職責：① 送出 index.html（單一自足檔案）
//       ② /api/* 讀寫 Railway volume 上的 SQLite（見 store.js）
//       ③ 登入閘門：線上預設開啟，走 OutsideFramework 中央登入（Google）
//
// 登入流程：OutsideFramework 是唯一跟 Google 對話的服務，這裡只驗證它簽發的 handoff
// token，驗過一次後自己發一張短期 session cookie。閘門寫法照抄 globe-invest／
// gaoye-mock-exam（含迴圈斷路器），出事時各服務症狀一致好排查。
//
// 與 gaoye 的一個刻意差異：未登入的 /api/* 一律回 401 JSON，不導向中央服務。
// 背景 fetch 跟著 302 跑去 ofw 的 /auth/google，會讓 ofw 重簽一張 state cookie，
// 理論上可能蓋掉使用者正在進行的那次登入的 nonce（gaoye 曾卡在「Invalid or expired
// login request」，這是候選原因之一）。只有頁面導覽才會被送去登入。

const http = require('http');
const fs = require('fs');
const path = require('path');
const auth = require('./auth');
const store = require('./store');
const images = require('./images');
const weather = require('./weather').create(store.open);
const chips = require('./chips').create(store.open);
const macro = require('./macro').create(store);

const PORT = Number(process.env.PORT) || 8080;
const ROOT = __dirname;

const CENTRAL_AUTH_ORIGIN = process.env.CENTRAL_AUTH_ORIGIN || 'https://ofw.up.railway.app';
const AUTH_SECRET = process.env.AUTH_SIGNING_SECRET || '';
const AUTHORIZED_EMAILS = (process.env.AUTHORIZED_EMAILS || '')
  .split(',').map(e => e.trim().toLowerCase()).filter(Boolean);
const SESSION_COOKIE = 'elb_sid';
const HANDOFF_TRY_COOKIE = 'elb_hs';
const SESSION_TTL_SEC = 12 * 60 * 60;

// cookie 旗標與本服務 origin 一律來自設定，絕不取自請求標頭。
const IS_PROD =
  process.env.NODE_ENV === 'production' ||
  !!process.env.RAILWAY_PROJECT_ID ||
  !!process.env.RAILWAY_ENVIRONMENT_NAME;
const DEFAULT_ORIGIN = 'https://event-linkbook-production.up.railway.app';
const SELF_ORIGIN = process.env.PUBLIC_ORIGIN || DEFAULT_ORIGIN;
const ALLOWED_HOSTS = new Set([new URL(SELF_ORIGIN).host.toLowerCase(), new URL(DEFAULT_ORIGIN).host]);
const LOCAL_HOST_RE = /^(localhost|127\.0\.0\.1)(:\d+)?$/;

// 線上預設需登入（投資筆記是私人資料）。萬一中央登入壞掉、人被鎖在外面，可以把
// service 變數 REQUIRE_LOGIN 設成 0 暫時關閉 —— 但那等於任何知道網址的人都能讀寫。
const AUTH_REQUIRED = IS_PROD && !/^(0|false|no)$/i.test(process.env.REQUIRE_LOGIN || '');

if (AUTH_REQUIRED && !AUTH_SECRET) console.error('WARNING: AUTH_SIGNING_SECRET 未設定 —— 沒有人登得進來。');
if (AUTH_REQUIRED && !AUTHORIZED_EMAILS.length) console.error('WARNING: AUTHORIZED_EMAILS 未設定 —— 沒有人登得進來。');

function nowSec() { return Math.floor(Date.now() / 1000); }

function selfOrigin(req) {
  const host = String(req.headers.host || '').toLowerCase();
  if (!IS_PROD && LOCAL_HOST_RE.test(host)) return 'http://' + host;
  if (ALLOWED_HOSTS.has(host)) return 'https://' + host;
  return SELF_ORIGIN;
}

function getSessionEmail(req) {
  const cookies = auth.parseCookies(req.headers.cookie);
  const payload = auth.verifyFor(cookies[SESSION_COOKIE], AUTH_SECRET, { aud: selfOrigin(req), typ: auth.TYP_SESSION });
  if (!payload || !payload.email) return null;
  if (!AUTHORIZED_EMAILS.includes(payload.email.toLowerCase())) return null;
  return payload.email.toLowerCase();
}

const authFailLimiter = auth.makeRateLimiter({ windowMs: 10 * 60 * 1000, max: 30 });

function securityHeaders(extra) {
  const h = Object.assign({
    'Content-Security-Policy': "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; connect-src 'self'; frame-ancestors 'none'; base-uri 'none'; object-src 'none'; form-action 'self'",
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'DENY',
    'Referrer-Policy': 'no-referrer',
    'Cache-Control': 'no-store',
  }, extra || {});
  if (IS_PROD) h['Strict-Transport-Security'] = 'max-age=31536000; includeSubDomains';
  return h;
}

function sendJSON(res, code, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(code, securityHeaders({ 'content-type': 'application/json; charset=utf-8', 'content-length': Buffer.byteLength(body) }));
  res.end(body);
}

function readBody(req, limit) {
  return new Promise((resolve, reject) => {
    let n = 0; const chunks = [];
    req.on('data', c => {
      n += c.length;
      if (n > limit) { reject(Object.assign(new Error('內容太大'), { status: 413 })); req.destroy(); return; }
      chunks.push(c);
    });
    req.on('end', () => {
      try { resolve(chunks.length ? JSON.parse(Buffer.concat(chunks).toString('utf8')) : {}); }
      catch (e) { reject(Object.assign(new Error('JSON 格式錯誤'), { status: 400 })); }
    });
    req.on('error', reject);
  });
}

// 寫入請求只接受同源（擋 CSRF 的跨站那一半；session cookie 本身也是 SameSite=Lax）。
function isSameOrigin(req) {
  const site = req.headers['sec-fetch-site'];
  if (site) return site === 'same-origin';
  const origin = req.headers.origin;
  if (origin) return origin === selfOrigin(req);
  return false;
}

const INDEX_PATH = path.join(ROOT, 'index.html');

function serveIndex(res) {
  fs.readFile(INDEX_PATH, (err, buf) => {
    if (err) { res.writeHead(500).end('index.html missing'); return; }
    res.writeHead(200, securityHeaders({ 'content-type': 'text/html; charset=utf-8', 'Cache-Control': 'no-cache' }));
    res.end(buf);
  });
}

// 回傳 email ＝放行；回傳 null ＝已回應（導向或拒絕），呼叫端直接 return。
function gate(req, res, isApi) {
  if (!AUTH_REQUIRED) return IS_PROD ? 'owner@local' : 'dev@localhost';

  const email = getSessionEmail(req);
  if (email) return email;

  if (isApi) { sendJSON(res, 401, { error: 'login required' }); return null; }

  const incomingUrl = new URL(req.url, selfOrigin(req));
  const incomingToken = incomingUrl.searchParams.get('auth');
  const tokenPayload = incomingToken
    ? auth.verifyFor(incomingToken, AUTH_SECRET, { aud: selfOrigin(req), typ: auth.TYP_HANDOFF })
    : null;
  const tokenOk = tokenPayload && tokenPayload.email && AUTHORIZED_EMAILS.includes(tokenPayload.email.toLowerCase());

  if (tokenOk) {
    const sessionToken = auth.signFor({ email: tokenPayload.email.toLowerCase(), aud: selfOrigin(req),
      typ: auth.TYP_SESSION, exp: nowSec() + SESSION_TTL_SEC }, AUTH_SECRET);
    incomingUrl.searchParams.delete('auth');
    res.writeHead(302, securityHeaders({
      'Set-Cookie': [
        auth.cookieHeader(SESSION_COOKIE, sessionToken, { maxAgeSec: SESSION_TTL_SEC, httpOnly: true, secure: IS_PROD }),
        auth.clearCookieHeader(HANDOFF_TRY_COOKIE, { secure: IS_PROD }),
      ],
      // ?auth= 會經由 Referer、歷史與 log 外洩，拿到就立刻從網址拿掉。
      Location: incomingUrl.pathname + (incomingUrl.search || ''),
    }));
    res.end();
    return null;
  }

  if (!authFailLimiter(auth.clientIp(req))) {
    res.writeHead(429, securityHeaders({ 'content-type': 'text/plain; charset=utf-8' }));
    res.end('Too many attempts. Try again later.');
    return null;
  }

  // 迴圈斷路器：帶了 token 卻仍驗不過時，再簽一張同樣會失敗，寧可大聲失敗一次。
  if (incomingToken && auth.parseCookies(req.headers.cookie)[HANDOFF_TRY_COOKIE]) {
    res.writeHead(503, securityHeaders({
      'content-type': 'text/html; charset=utf-8',
      'Set-Cookie': auth.clearCookieHeader(HANDOFF_TRY_COOKIE, { secure: IS_PROD }),
    }));
    res.end('<h1>登入交接失敗</h1><p>中央登入服務簽發的憑證無法在此服務驗證。若剛完成部署，請稍候一分鐘再重試。</p>'
      + '<p><a href="/">重試</a></p>');
    return null;
  }

  incomingUrl.searchParams.delete('auth');
  const returnTo = selfOrigin(req) + incomingUrl.pathname + (incomingUrl.search || '');
  res.writeHead(302, securityHeaders({
    'Set-Cookie': auth.cookieHeader(HANDOFF_TRY_COOKIE, '1', { maxAgeSec: 120, httpOnly: true, secure: IS_PROD }),
    Location: CENTRAL_AUTH_ORIGIN + '/auth/handoff?return_to=' + encodeURIComponent(returnTo),
  }));
  res.end();
  return null;
}

// /api/<kind>/<id> 的 CRUD 對照
const KINDS = {
  events: { create: store.createEvent, update: store.updateEvent, remove: store.removeEvent },
  companies: { create: store.createCompany, update: store.updateCompany, remove: store.removeCompany },
  blocks: { create: store.createBlock, update: store.updateBlock, remove: store.removeBlock },
  theses: { create: store.createThesis, update: store.updateThesis, remove: store.removeThesis },
  images: { create: b => images.add(store.open(), b), update: (id, b) => images.update(store.open(), id, b), remove: id => images.remove(store.open(), id), bodyMax: 8 * 1024 * 1024 },
};

async function handleApi(req, res, pathname, email) {
  const m = req.method;
  if (m !== 'GET' && !isSameOrigin(req)) return sendJSON(res, 403, { error: 'cross-site request refused' });

  if (pathname === '/api/all' && m === 'GET') return sendJSON(res, 200, Object.assign({ email }, store.all()));
  if (pathname === '/api/weather' && m === 'GET') return sendJSON(res, 200, await weather.get());
  if (pathname === '/api/chips' && m === 'GET') return sendJSON(res, 200, chips.get());
  if (pathname === '/api/macro' && m === 'GET') return sendJSON(res, 200, macro.get());
  if (pathname === '/api/export' && m === 'GET') {
    const body = JSON.stringify(store.exportAll(), null, 2);
    const day = new Date().toISOString().slice(0, 10);
    res.writeHead(200, securityHeaders({
      'content-type': 'application/json; charset=utf-8',
      'content-disposition': 'attachment; filename="event-linkbook-' + day + '.json"',
    }));
    return res.end(body);
  }
  if (pathname === '/api/import' && m === 'POST') {
    const body = await readBody(req, 20 * 1024 * 1024);
    const done = store.importAll(body);
    macro.relink(); // 匯入是整批取代，檔案裡沒有的自動總經事件要補回來
    return sendJSON(res, 200, done);
  }

  if (pathname === '/api/events/batch' && m === 'POST') return sendJSON(res, 200, store.batchEvents(await readBody(req, 1024 * 1024)));
  if (pathname === '/api/blocks/order' && m === 'POST') return sendJSON(res, 200, store.orderBlocks(await readBody(req, 1024 * 1024)));

  const parts = pathname.split('/').filter(Boolean); // ['api', kind, id?]
  const kind = KINDS[parts[1]];
  if (!kind || parts.length > 3) return sendJSON(res, 404, { error: 'no such endpoint' });
  const id = parts[2];
  if (parts[1] === 'images' && id && m === 'GET') {
    const im = images.get(store.open(), id);
    // 圖片內容不會改（換圖＝新編號），可以長期快取
    res.writeHead(200, securityHeaders({ 'content-type': im.mime, 'content-length': im.data.length, 'Cache-Control': 'private, max-age=31536000, immutable' }));
    return res.end(im.data);
  }
  if (!id && m === 'POST') return sendJSON(res, 200, kind.create(await readBody(req, kind.bodyMax || 1024 * 1024)));
  if (id && m === 'PATCH') return sendJSON(res, 200, kind.update(id, await readBody(req, 1024 * 1024)));
  if (id && m === 'DELETE') return sendJSON(res, 200, kind.remove(id));
  return sendJSON(res, 405, { error: 'method not allowed' });
}

const server = http.createServer(async (req, res) => {
  let pathname = '/';
  try { pathname = decodeURIComponent(new URL(req.url, 'http://x').pathname); }
  catch (e) { res.writeHead(400).end('bad request'); return; }

  if (pathname === '/healthz') { res.writeHead(200, { 'content-type': 'text/plain' }).end('ok'); return; }
  // 瀏覽器自動抓的圖示不進閘門，免得它觸發一次多餘的登入導向。
  if (pathname === '/favicon.ico') { res.writeHead(204).end(); return; }

  if (pathname === '/auth/logout') {
    res.writeHead(302, securityHeaders({
      'Set-Cookie': [auth.clearCookieHeader(SESSION_COOKIE, { secure: IS_PROD }), auth.clearCookieHeader(HANDOFF_TRY_COOKIE, { secure: IS_PROD })],
      Location: CENTRAL_AUTH_ORIGIN + '/',
    }));
    res.end();
    return;
  }

  const isApi = pathname.startsWith('/api/');
  const email = gate(req, res, isApi);
  if (email === null) return;

  if (!isApi) {
    if (req.method !== 'GET' && req.method !== 'HEAD') { res.writeHead(405).end('method not allowed'); return; }
    // 單頁應用：所有頁面路徑都送 index.html，前端用 #hash 切換檢視。
    if (pathname !== '/') { res.writeHead(302, { Location: '/' }).end(); return; }
    serveIndex(res);
    return;
  }

  try { await handleApi(req, res, pathname, email); }
  catch (e) {
    const status = e && e.status || 500;
    if (status === 500) console.error('[api]', e && e.stack);
    if (!res.headersSent) sendJSON(res, status, { error: status === 500 ? 'internal' : e.message });
  }
});

store.open();
chips.start();
macro.start();
server.listen(PORT, () => {
  console.log('event-linkbook listening on :' + PORT + '  db=' + store.DB_PATH
    + (AUTH_REQUIRED ? '  (需登入，中央認證 ' + CENTRAL_AUTH_ORIGIN + ')' : '  (免登入)'));
});
