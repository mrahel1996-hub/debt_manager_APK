// عميل الوسيط على الهاتف: اتصال صادر دائم بالوسيط، ينفّذ طلبات الزبائن على الخادم المحلي ويعيد الرد.
// لا يفتح أي منفذ للإنترنت — الاتصال دائماً من الهاتف إلى الوسيط.
const http = require('http');
const WebSocket = require('ws');
const { isAllowed } = require('./allowlist');

function startRelayClient({ url, key, port }) {
  if (!url || !key) { console.log('[relay] غير مفعّل — لا يوجد RELAY_URL/RELAY_KEY'); return; }
  const wsUrl = url.replace(/^http/i, 'ws').replace(/\/+$/, '') + '/_phone';
  const active = new Map();      // id -> http.ClientRequest
  let ws, retry = 1000, lastPing = Date.now(), watchdog;

  function connect() {
    ws = new WebSocket(wsUrl, { headers: { 'x-relay-key': key }, handshakeTimeout: 15000, maxPayload: 4 * 1024 * 1024 });
    ws.on('open', () => { retry = 1000; lastPing = Date.now(); console.log('[relay] متصل بالوسيط'); });
    ws.on('ping', () => { lastPing = Date.now(); });
    ws.on('message', data => {
      lastPing = Date.now();
      let m; try { m = JSON.parse(data.toString()); } catch (e) { return; }
      if (m.t === 'req') handle(m);
      else if (m.t === 'abort') { const r = active.get(m.id); if (r) { try { r.destroy(); } catch (e) {} active.delete(m.id); } }
    });
    ws.on('close', () => { for (const r of active.values()) { try { r.destroy(); } catch (e) {} } active.clear(); schedule(); });
    ws.on('error', e => console.log('[relay] خطأ اتصال:', e.message));
  }
  function schedule() { setTimeout(connect, retry); retry = Math.min(retry * 2, 30000); }
  // إن لم يصلنا نبض من الوسيط لمدة 70 ثانية نعيد الاتصال
  watchdog = setInterval(() => { if (ws && ws.readyState === 1 && Date.now() - lastPing > 70000) { try { ws.terminate(); } catch (e) {} } }, 15000);

  function send(o) { if (ws && ws.readyState === 1) ws.send(JSON.stringify(o)); }

  function handle(m) {
    const id = m.id;
    // فحص ثانٍ مستقل عن الوسيط: لو اختُرق الوسيط لا يصل لمسارات المسؤول
    if (!isAllowed(m.method, m.path)) return send({ t: 'head', id, status: 403, headers: { 'content-type': 'application/json' } }), send({ t: 'chunk', id, data: Buffer.from('{"error":"ممنوع"}').toString('base64') }), send({ t: 'end', id });
    const body = m.body ? Buffer.from(m.body, 'base64') : null;
    if (body && body.length > 300 * 1024) return send({ t: 'error', id });
    const headers = Object.assign({}, m.headers);
    delete headers['x-device-uuid'];            // لا هوية مسؤول من الإنترنت أبداً
    if (body) headers['content-length'] = body.length;
    const req = http.request({ host: '127.0.0.1', port, method: m.method, path: m.path, headers }, res => {
      const h = { 'content-type': res.headers['content-type'] || 'application/json' };
      send({ t: 'head', id, status: res.statusCode, headers: h });
      res.on('data', c => send({ t: 'chunk', id, data: c.toString('base64') }));
      res.on('end', () => { active.delete(id); send({ t: 'end', id }); });
      res.on('error', () => { active.delete(id); send({ t: 'end', id }); });
    });
    active.set(id, req);
    req.on('error', () => { active.delete(id); send({ t: 'error', id }); });
    if (body) req.write(body);
    req.end();
  }
  connect();
}
module.exports = { startRelayClient };
