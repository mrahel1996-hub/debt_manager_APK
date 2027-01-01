// نقطة بدء Node على الهاتف: يضبط البيئة ثم يشغّل الخادم المحلي ثم يوصل الوسيط.
const fs = require('fs');
const path = require('path');
const http = require('http');

// ── تشخيص: سجلّ حيّ على 127.0.0.1:3001/log تقرؤه شاشة التحميل عند تعذّر التشغيل ──
const LOG = [];
function rec(kind, args) { try { LOG.push(new Date().toISOString().slice(11, 19) + ' ' + kind + ' ' + args.map(a => (a && a.stack) || (typeof a === 'string' ? a : JSON.stringify(a))).join(' ')); if (LOG.length > 300) LOG.shift(); } catch (e) {} }
for (const k of ['log', 'warn', 'error']) { const o = console[k].bind(console); console[k] = (...a) => { rec(k, a); try { o(...a); } catch (e) {} }; }
try {
  const logServer = http.createServer((req, res) => {
    res.writeHead(200, { 'Content-Type': 'text/plain; charset=utf-8', 'Access-Control-Allow-Origin': '*', 'Cache-Control': 'no-store' });
    res.end(LOG.join('\n') || '(لا سجلّ بعد)');
  }).on('error', () => {}).listen(3001, '127.0.0.1');
  // يُغلق سجلّ التشخيص بمجرد أن يعمل الخادم، فلا يبقى مكشوفاً
  global.onServerReady = () => { try { logServer.close(); logServer.closeAllConnections(); } catch (e) {} };
} catch (e) {}
console.log('[boot] Node ' + process.version + ' — بدء التشغيل');

let dataDir = process.env.DATA_DIR;
try { const { getDataPath } = require('bridge'); if (!dataDir) dataDir = path.join(getDataPath(), 'debt-data'); } catch (e) { /* خارج التطبيق (اختبار محلي) */ }
if (!dataDir) dataDir = path.join(__dirname, 'data');
process.env.DATA_DIR = dataDir;
process.env.HOST = '127.0.0.1';        // الخادم المحلي لا يستمع إلا لنفس الهاتف
process.env.PORT = process.env.PORT || '3000';
process.env.USE_SQL_ASM = process.env.USE_SQL_ASM || '1';
process.env.TZ = process.env.TZ || 'Asia/Hebron';

let cfg = {};
try { cfg = JSON.parse(fs.readFileSync(path.join(__dirname, 'relay-config.json'), 'utf8')); } catch (e) {}
const RELAY_URL = process.env.RELAY_URL || cfg.url || '';
const RELAY_KEY = process.env.RELAY_KEY || cfg.key || '';
if (RELAY_URL) process.env.PUBLIC_URL = RELAY_URL.replace(/\/+$/, '');   // رمز QR للزبائن يشير إلى رابط الوسيط

process.on('uncaughtException', e => console.error('[uncaught]', e && e.stack || e));
process.on('unhandledRejection', e => console.error('[unhandled]', e));

try { require('./server.js'); } catch (e) { console.error('[server.js فشل التحميل]', e); }
// نمهل الخادم ثانية ليبدأ الاستماع ثم نوصل الوسيط
setTimeout(() => require('./relay-client').startRelayClient({ url: RELAY_URL, key: RELAY_KEY, port: Number(process.env.PORT) }), 1500);
