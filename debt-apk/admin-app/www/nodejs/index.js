// نقطة بدء Node على الهاتف: يضبط البيئة ثم يشغّل الخادم المحلي ثم يوصل الوسيط.
const fs = require('fs');
const path = require('path');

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

require('./server.js');
// نمهل الخادم ثانية ليبدأ الاستماع ثم نوصل الوسيط
setTimeout(() => require('./relay-client').startRelayClient({ url: RELAY_URL, key: RELAY_KEY, port: Number(process.env.PORT) }), 1500);
