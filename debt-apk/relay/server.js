// الوسيط (Relay) — لا قاعدة بيانات ولا ملفات كتابة. يمرّر طلبات الزبائن إلى هاتف المسؤول عبر WebSocket.
const express = require('express');
const http = require('http');
const path = require('path');
const crypto = require('crypto');
const { WebSocketServer } = require('ws');
const { isAllowed } = require('./allowlist');

const RELAY_KEY = process.env.RELAY_KEY || '';
if (RELAY_KEY.length < 24) { console.error('RELAY_KEY مطلوب (24 حرفاً على الأقل)'); process.exit(1); }
const PORT = process.env.PORT || 4000;
const REQ_TIMEOUT_MS = 25000;
const MAX_BODY = 200 * 1024;          // 200KB لجسم الطلب
const MAX_RESP = 8 * 1024 * 1024;     // 8MB للرد العادي
const MAX_PENDING = 200;

const app = express();
app.set('trust proxy', 1);            // Render خلف بروكسي واحد
app.disable('x-powered-by');
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Referrer-Policy', 'no-referrer');
  next();
});

// ── حالة الهاتف ──
let phone = null;                      // اتصال WebSocket الحالي
const pending = new Map();             // id -> { res, timer, bytes, sse, ip }
let seq = 0;

function keyOk(k) {
  const a = Buffer.from(String(k || '')), b = Buffer.from(RELAY_KEY);
  return a.length === b.length && crypto.timingSafeEqual(a, b);
}

// ── تحديد معدل بسيط لكل IP ──
const buckets = new Map();
function limited(ip, max, windowMs, tag) {
  const k = tag + ip, now = Date.now();
  let b = buckets.get(k);
  if (!b || now - b.start > windowMs) b = { start: now, n: 0 };
  b.n++; buckets.set(k, b);
  return b.n > max;
}
setInterval(() => { const c = Date.now() - 120000; for (const [k, b] of buckets) if (b.start < c) buckets.delete(k); }, 60000);
const sseByIp = new Map();

// ── ملفات واجهة الزبون الثابتة (لا بيانات فيها) ──
const PUB = path.join(__dirname, 'public');
app.get(['/', '/join'], (req, res) => res.sendFile(path.join(PUB, 'customer.html')));
app.get('/c/:pqr', (req, res) => res.sendFile(path.join(PUB, 'customer.html')));
app.get('/health', (req, res) => res.json({ ok: true, phone: !!phone }));
app.use(express.static(PUB, { index: false, dotfiles: 'ignore' }));

// ── تمرير API ──
const rawBody = express.raw({ type: '*/*', limit: MAX_BODY });
app.all(/^\/(api|customer-events)(\/|$)/, rawBody, (req, res) => {
  const ip = req.ip || 'unknown';
  if (!isAllowed(req.method, req.originalUrl)) return res.status(404).json({ error: 'غير موجود' });
  if (limited(ip, 150, 60000, 'r')) return res.status(429).json({ error: 'طلبات كثيرة — حاول لاحقاً' });
  if (!phone || phone.readyState !== 1) return res.status(503).json({ error: 'المطعم غير متصل حالياً، حاول بعد قليل', offline: true });
  if (pending.size >= MAX_PENDING) return res.status(503).json({ error: 'الخدمة مشغولة' });

  const sse = req.path === '/customer-events';
  if (sse) {
    const n = sseByIp.get(ip) || 0;
    if (n >= 4) return res.status(429).end();
    sseByIp.set(ip, n + 1);
  }

  // تنظيف: لا يصل إلى الهاتف أي هوية مسؤول من الزبون
  const u = new URL(req.originalUrl, 'http://x');
  let body = Buffer.isBuffer(req.body) && req.body.length ? req.body : null;
  if (body && /json/i.test(req.headers['content-type'] || '')) {
    try {
      const j = JSON.parse(body.toString('utf8'));
      if (j && typeof j === 'object') { delete j.device_uuid; delete j.admin_uuid; body = Buffer.from(JSON.stringify(j)); }
    } catch (e) { return res.status(400).json({ error: 'JSON غير صالح' }); }
  }
  const h = {};
  for (const k of ['content-type', 'x-customer-uuid', 'accept-language', 'user-agent', 'accept']) if (req.headers[k]) h[k] = String(req.headers[k]).slice(0, 300);
  h['x-forwarded-for'] = ip;
  h['x-via-relay'] = '1';

  const id = ++seq;
  const entry = { res, ip, sse, bytes: 0, started: false };
  entry.timer = sse ? null : setTimeout(() => finish(id, 504, { error: 'انتهت مهلة الاتصال بالمطعم' }), REQ_TIMEOUT_MS);
  pending.set(id, entry);
  const cleanup = () => {
    const e = pending.get(id); if (!e) return;
    clearTimeout(e.timer); pending.delete(id);
    if (e.sse) sseByIp.set(e.ip, Math.max(0, (sseByIp.get(e.ip) || 1) - 1));
    if (phone && phone.readyState === 1) phone.send(JSON.stringify({ t: 'abort', id }));
  };
  res.on('close', cleanup);
  phone.send(JSON.stringify({ t: 'req', id, method: req.method, path: u.pathname + u.search, headers: h, body: body ? body.toString('base64') : '' }));
});

function finish(id, status, obj) {
  const e = pending.get(id); if (!e) return;
  clearTimeout(e.timer);
  if (!e.res.headersSent) e.res.status(status).json(obj); else e.res.end();
  pending.delete(id);
  if (e.sse) sseByIp.set(e.ip, Math.max(0, (sseByIp.get(e.ip) || 1) - 1));
}

app.use((req, res) => res.status(404).json({ error: 'غير موجود' }));

// ── WebSocket الخاص بهاتف المسؤول ──
const server = http.createServer(app);
const wss = new WebSocketServer({ noServer: true, maxPayload: MAX_RESP + 1024 * 1024 });
server.on('upgrade', (req, socket, head) => {
  const u = new URL(req.url, 'http://x');
  if (u.pathname !== '/_phone' || !keyOk(req.headers['x-relay-key'])) { socket.write('HTTP/1.1 401 Unauthorized\r\n\r\n'); return socket.destroy(); }
  wss.handleUpgrade(req, socket, head, ws => wss.emit('connection', ws));
});

wss.on('connection', ws => {
  if (phone && phone !== ws) { try { phone.close(4000, 'replaced'); } catch (e) {} }
  phone = ws; ws.alive = true;
  console.log('[relay] الهاتف متصل');
  ws.on('pong', () => { ws.alive = true; });
  ws.on('message', data => {
    let m; try { m = JSON.parse(data.toString()); } catch (e) { return; }
    const e = pending.get(m.id); if (!e) return;
    if (m.t === 'head') {
      e.started = true;
      const ct = (m.headers && m.headers['content-type']) || 'application/json; charset=utf-8';
      e.res.status(m.status || 502);
      e.res.setHeader('Content-Type', ct);
      e.res.setHeader('Cache-Control', 'no-store');
      if (e.sse) { e.res.setHeader('Connection', 'keep-alive'); e.res.flushHeaders(); }
    } else if (m.t === 'chunk') {
      const buf = Buffer.from(m.data || '', 'base64');
      e.bytes += buf.length;
      if (!e.sse && e.bytes > MAX_RESP) return finish(m.id, 502, { error: 'الرد كبير جداً' });
      if (e.sse) clearTimeout(e.timer);
      try { e.res.write(buf); } catch (er) {}
    } else if (m.t === 'end') {
      clearTimeout(e.timer);
      try { e.res.end(); } catch (er) {}
      pending.delete(m.id);
      if (e.sse) sseByIp.set(e.ip, Math.max(0, (sseByIp.get(e.ip) || 1) - 1));
    } else if (m.t === 'error') {
      finish(m.id, 502, { error: 'تعذّر الاتصال بالمطعم' });
    }
  });
  ws.on('close', () => {
    if (phone === ws) {
      phone = null; console.log('[relay] الهاتف انقطع');
      for (const id of [...pending.keys()]) finish(id, 503, { error: 'المطعم غير متصل حالياً', offline: true });
    }
  });
});
// نبض دوري لاكتشاف الانقطاع الصامت
setInterval(() => {
  if (!phone) return;
  if (phone.alive === false) { try { phone.terminate(); } catch (e) {} return; }
  phone.alive = false; try { phone.ping(); } catch (e) {}
}, 25000);

server.listen(PORT, () => console.log('[relay] يعمل على المنفذ ' + PORT));
