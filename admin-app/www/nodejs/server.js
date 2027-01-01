if (!process.env.TZ) process.env.TZ = 'Asia/Hebron'; // توقيت فلسطين افتراضياً — يضبط datetime('now','localtime')
const express = require('express');
const path = require('path');
const QRCode = require('qrcode');
const XLSX = require('xlsx');
const os = require('os');
const fs = require('fs');
// على الهاتف نستخدم نسخة asm.js الخالية من WebAssembly لضمان العمل داخل Node المدمج
const initSqlJs = process.env.USE_SQL_ASM === '1' ? require('sql.js/dist/sql-asm.js') : require('sql.js');
const crypto = require('crypto');
const webpush = require('web-push');

// أسماء المصادر البنكية المعروفة (تُستخدم بالترحيل التلقائي وبإعادة الإنشاء الذاتي)
const BANK_SRC_LABELS = {
  palislam: 'بنك فلسطين', quds: 'بنك القدس',
  jawwal: 'جوال بي', mohammad: 'فلسطين محمد'
};

const app = express();
// الطلبات القادمة عبر الوسيط تصل من 127.0.0.1 مع X-Forwarded-For = عنوان الزبون الحقيقي
app.set('trust proxy', 'loopback');

// ════ توحيد التاريخ والوقت (نفس منطق admin.html) ════
// التخزين: التاريخ YYYY-MM-DD والوقت HH:mm:ss (24 ساعة) بتوقيت فلسطين | العرض: DD/MM/YYYY و HH:mm
const BK_TZ='Asia/Hebron';
const BK_DTF=new Intl.DateTimeFormat('en-GB',{timeZone:BK_TZ,hourCycle:'h23',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit'});
function bkPalParts(ms){const o={};BK_DTF.formatToParts(new Date(ms)).forEach(p=>{if(p.type!=='literal')o[p.type]=+p.value;});return{y:o.year,mo:o.month,d:o.day,h:o.hour%24,mi:o.minute,s:o.second};}
function bkTzOff(ms){const p=bkPalParts(ms);return Date.UTC(p.y,p.mo-1,p.d,p.h,p.mi,p.s)-Math.floor(ms/1000)*1000;}
function bkAr2En(s){return String(s).replace(/[\u0660-\u0669]/g,c=>c.charCodeAt(0)-1632).replace(/[\u06F0-\u06F9]/g,c=>c.charCodeAt(0)-1776).replace(/[\u200e\u200f\u202a-\u202e]/g,'').replace(/،/g,',');}
function bkValidYMD(y,m,d){if(!(y>=1900&&y<=2100&&m>=1&&m<=12&&d>=1&&d<=31))return false;const t=new Date(Date.UTC(y,m-1,d));return t.getUTCFullYear()===y&&t.getUTCMonth()===m-1&&t.getUTCDate()===d;}
// يحوّل أي تاريخ/وقت (نص بأي صيغة شائعة، أرقام عربية، رقم Excel التسلسلي، Date) إلى {date:'YYYY-MM-DD',time:'HH:mm:ss'} — فارغ إن تعذّر الفهم
function bkParseDT(v){
  const E={date:'',time:''},f2=n=>String(n).padStart(2,'0');
  if(v==null||v==='')return E;
  const fromSerial=n=>{if(!(n>=20000&&n<=80000))return E;const days=Math.floor(n),secs=Math.round((n-days)*86400);const dt=new Date(Date.UTC(1899,11,30)+days*86400000);const yy=dt.getUTCFullYear(),mo=dt.getUTCMonth()+1,da=dt.getUTCDate();if(!bkValidYMD(yy,mo,da))return E;return{date:`${yy}-${f2(mo)}-${f2(da)}`,time:secs>0&&secs<86400?`${f2(Math.floor(secs/3600))}:${f2(Math.floor(secs%3600/60))}:${f2(secs%60)}`:''};};
  if(v instanceof Date){if(isNaN(v))return E;const t=`${f2(v.getHours())}:${f2(v.getMinutes())}:${f2(v.getSeconds())}`;return{date:`${v.getFullYear()}-${f2(v.getMonth()+1)}-${f2(v.getDate())}`,time:t==='00:00:00'?'':t};}
  if(typeof v==='number')return fromSerial(v);
  let s=bkAr2En(v).trim();if(!s)return E;
  if(/^\d{5}(\.\d+)?$/.test(s))return fromSerial(parseFloat(s));
  let time='';
  const tm=s.match(/(\d{1,2}):(\d{2})(?::(\d{2}))?(?:\.\d+)?\s*([AaPp]\.?\s?[Mm]\.?|ص|م)?/);
  if(tm){let hh=+tm[1],mi=+tm[2],ss=+(tm[3]||0);const ap=(tm[4]||'').replace(/[.\s]/g,'').toLowerCase();
    if(ap==='pm'||ap==='م'){if(hh<12)hh+=12;}else if(ap==='am'||ap==='ص'){if(hh===12)hh=0;}
    if(hh<=23&&mi<=59&&ss<=59)time=`${f2(hh)}:${f2(mi)}:${f2(ss)}`;
    s=s.replace(tm[0],' ');}
  s=s.replace(/[T,]/g,' ').replace(/Z$/i,'').replace(/\s+/g,' ').trim();
  let y,m,d,mm;
  if((mm=s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/))){y=+mm[1];m=+mm[2];d=+mm[3];if(m>12&&d<=12){const t=m;m=d;d=t;}}
  else if((mm=s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4}|\d{2})$/))){d=+mm[1];m=+mm[2];y=mm[3].length===2?2000+(+mm[3]):+mm[3];if(m>12&&d<=12){const t=m;m=d;d=t;}}
  else return{date:'',time};
  if(!bkValidYMD(y,m,d))return{date:'',time};
  return{date:`${y}-${f2(m)}-${f2(d)}`,time};
}
function bkND(v){return bkParseDT(v).date;}
function bkTo24(v){return bkParseDT(v).time;}
// تاريخ + وقت (بتوقيت فلسطين) → ميلي ثانية للترتيب
function bkPDMs(d,t){const dd=String(d==null?'':d).trim();const nd=/^\d{4}-\d{2}-\d{2}$/.test(dd)?dd:bkParseDT(d).date;if(!nd)return 0;const[y,mo,da]=nd.split('-').map(Number);const tt=bkParseDT(t||'').time||'00:00:00';const[hh,mi,ss]=tt.split(':').map(Number);const g=Date.UTC(y,mo-1,da,hh,mi,ss);let e=g-bkTzOff(g);e=g-bkTzOff(e);return e||0;}
function bkMsD(ms){const p=bkPalParts(ms);return`${p.y}-${String(p.mo).padStart(2,'0')}-${String(p.d).padStart(2,'0')}`;}
function bkMsT(ms){const p=bkPalParts(ms);return`${String(p.h).padStart(2,'0')}:${String(p.mi).padStart(2,'0')}:${String(p.s).padStart(2,'0')}`;}

// تطبيع تاريخ/وقت حركة واردة: يوحّد الصيغة ويعيد حساب الترتيب. إن تعذّر فهم التاريخ يُبقى النص كما هو (لا نُسقط بيانات)
function normDT(t){
  const rawD=t.date||t.tx_date||'', rawT=t.time||t.tx_time||'';
  const pd=bkParseDT(rawD), tp=rawT?bkParseDT(rawT).time:'';
  const date=pd.date||String(rawD);
  const time=tp||pd.time||(rawT&&!tp?String(rawT):'');
  let sm=Number(t.sortMs||t.sort_ms)||0;
  if(pd.date&&(pd.date!==rawD||!sm)) sm=bkPDMs(pd.date,time);
  return {date,time,sortMs:sm};
}
function fmtDMY(d){const m=String(d||'').match(/^(\d{4})-(\d{2})-(\d{2})$/);return m?`${m[3]}/${m[2]}/${m[1]}`:String(d||'');}


// SECURITY FIX — basic hardening headers. No CSP here on purpose: admin.html
// relies heavily on inline <script>/onclick and SheetJS/XLSX (which needs
// eval), so a strict CSP would break the UI without a larger refactor first.
// These headers are safe additions that don't affect functionality.
app.use((req, res, next) => {
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('X-Frame-Options', 'DENY');
  res.setHeader('Referrer-Policy', 'no-referrer');
  next();
});

// ضغط ردود JSON (gzip) لتقليل حجم التحميل — بدون إضافة مكتبات
const zlib = require('zlib');
app.use((req, res, next) => {
  if (!req.path.startsWith('/api/') || !/\bgzip\b/.test(req.headers['accept-encoding'] || '')) return next();
  const origJson = res.json.bind(res);
  res.json = (obj) => {
    const str = JSON.stringify(obj === undefined ? null : obj);
    if (str.length < 1024 || res.headersSent) return origJson(obj);
    zlib.gzip(Buffer.from(str, 'utf8'), (err, buf) => {
      if (err) return origJson(obj);
      res.set({ 'Content-Type': 'application/json; charset=utf-8', 'Content-Encoding': 'gzip', 'Vary': 'Accept-Encoding', 'Content-Length': String(buf.length) });
      res.end(buf);
    });
    return res;
  };
  next();
});
app.use(express.json({ limit: '10mb' }));
app.use(express.static(path.join(__dirname, 'public')));

// خدمة ملفات .well-known مباشرة (لازم لـ TWA / Digital Asset Links)
app.use('/.well-known', express.static(path.join(__dirname, '.well-known')));

// SECURITY FIX #5 — Simple in-memory rate limiter (no external deps)
const _rateBuckets = new Map();
function rateLimit(keyFn, maxReq, windowMs) {
  return (req, res, next) => {
    const key = keyFn(req);
    const now = Date.now();
    let bucket = _rateBuckets.get(key);
    if (!bucket || now - bucket.start > windowMs) {
      bucket = { start: now, count: 1 };
    } else {
      bucket.count++;
    }
    _rateBuckets.set(key, bucket);
    if (bucket.count > maxReq) return res.status(429).json({ error: 'طلبات كثيرة — حاول لاحقاً' });
    next();
  };
}
const rlRegister = rateLimit(req => req.ip, 10, 60_000);          // 10 registrations/min per IP
const rlMessage  = rateLimit(req => req.body?.customer_id || req.ip, 30, 60_000); // 30 msgs/min per customer
// SECURITY — rate limit for identity PIN login/verification, keyed by phone
// number (not just IP) so an attacker can't spread guesses across many IPs
// against the same victim's phone, and a victim on one IP can't be locked
// out of trying other numbers.
const rlIdentityLogin = rateLimit(req => 'pin_'+(normPhone(String(req.body?.phone||''))||req.ip), 5, 15*60_000);

// ═══ PIN HELPERS ═══
// PIN من 4 أرقام فقط، ويُمنع اختيار أرقام بديهية سهلة التخمين
const TRIVIAL_PINS = new Set(['0000','1111','2222','3333','4444','5555','6666','7777','8888','9999','1234','4321','1212','0123','1122']);
function validatePin(pin){
  if(!pin || typeof pin!=='string' || !/^\d{4}$/.test(pin)) return {ok:false, error:'الرمز يجب أن يكون 4 أرقام'};
  if(TRIVIAL_PINS.has(pin)) return {ok:false, error:'اختر رمزاً أصعب على التخمين'};
  return {ok:true};
}


// مجلد البيانات: على الهاتف مجلد التطبيق الخاص (يبقى بعد التحديث)، وإلا مجلد المشروع
const DATA_DIR = process.env.DATA_DIR || __dirname;
try { fs.mkdirSync(DATA_DIR, { recursive: true }); } catch (e) {}
const DB_PATH = path.join(DATA_DIR, 'debt_manager.db');
let db;
let VAPID_PUBLIC_KEY = '';

// ═══ HELPERS ═══
function saveDB() { try { fs.writeFileSync(DB_PATH, Buffer.from(db.export())); dbDirty = true; } catch(e) { console.error('[saveDB ERROR]', e.message); } }

// ═══ نسخ احتياطي لملف قاعدة البيانات على Supabase Storage — اختياري، يعمل فقط
// لو متغيرات البيئة موجودة. الهدف: على استضافات فيها تخزين مؤقت (متل Render
// بدون Persistent Disk)، الملف بينحفظ برّا السيرفر وينزّل تلقائياً عند كل إقلاع
// جديد، بدون أي تعديل على طريقة تعامل الكود مع قاعدة البيانات نفسها. ═══
const SUPABASE_URL = (process.env.SUPABASE_URL || '').replace(/\/$/, '');
const SUPABASE_KEY = process.env.SUPABASE_SERVICE_KEY || '';
const SUPABASE_BUCKET = process.env.SUPABASE_BUCKET || 'db-backups';
const SUPABASE_BACKUP_PATH = process.env.SUPABASE_BACKUP_PATH || 'debt_manager.db';
const supabaseEnabled = !!(SUPABASE_URL && SUPABASE_KEY);
let dbDirty = false;

async function downloadBackupFromSupabase() {
  if (!supabaseEnabled) return false;
  try {
    const url = `${SUPABASE_URL}/storage/v1/object/${SUPABASE_BUCKET}/${SUPABASE_BACKUP_PATH}`;
    const res = await fetch(url, { headers: { Authorization: `Bearer ${SUPABASE_KEY}`, apikey: SUPABASE_KEY } });
    if (!res.ok) {
      if (res.status !== 400 && res.status !== 404) console.warn('[supabase backup] تعذّر جلب النسخة الاحتياطية، رمز الحالة:', res.status);
      else console.log('[supabase backup] لا توجد نسخة احتياطية سابقة — بدء بقاعدة بيانات جديدة');
      return false;
    }
    const buf = Buffer.from(await res.arrayBuffer());
    if (!buf.length) return false;
    fs.writeFileSync(DB_PATH, buf);
    console.log(`[supabase backup] تم تنزيل آخر نسخة احتياطية بنجاح (${buf.length} بايت)`);
    return true;
  } catch (e) {
    console.warn('[supabase backup] فشل تنزيل النسخة الاحتياطية:', e.message);
    return false;
  }
}

async function uploadBackupToSupabase() {
  if (!supabaseEnabled) return;
  try {
    const buf = fs.readFileSync(DB_PATH);
    const url = `${SUPABASE_URL}/storage/v1/object/${SUPABASE_BUCKET}/${SUPABASE_BACKUP_PATH}`;
    const res = await fetch(url, {
      method: 'POST',
      headers: {
        Authorization: `Bearer ${SUPABASE_KEY}`,
        apikey: SUPABASE_KEY,
        'Content-Type': 'application/octet-stream',
        'x-upsert': 'true'
      },
      body: buf
    });
    if (!res.ok) {
      const txt = await res.text().catch(() => '');
      console.warn('[supabase backup] فشل رفع النسخة الاحتياطية:', res.status, txt.slice(0, 200));
    }
  } catch (e) {
    console.warn('[supabase backup] خطأ أثناء الرفع:', e.message);
  }
}

if (supabaseEnabled) {
  // رفع دوري كل 60 ثانية بس لو فيه تغيير فعلي — بدل رفع الملف كامل بعد كل عملية كتابة
  setInterval(() => {
    if (dbDirty) { dbDirty = false; uploadBackupToSupabase(); }
  }, 60 * 1000);
  // محاولة أخيرة لرفع آخر نسخة عند إيقاف السيرفر (مثلاً قبل إعادة نشر على Render)
  process.on('SIGTERM', async () => {
    console.log('[supabase backup] SIGTERM — محاولة رفع نسخة أخيرة...');
    if (dbDirty) { dbDirty = false; await uploadBackupToSupabase(); }
    process.exit(0);
  });
  console.log('[supabase backup] النسخ الاحتياطي التلقائي مفعّل (Supabase Storage)');
} else {
  console.log('[supabase backup] غير مفعّل — أضف SUPABASE_URL و SUPABASE_SERVICE_KEY بمتغيرات البيئة لتفعيله');
}

// SECURITY FIX — scrypt with a random per-password salt, stored as "salt:hash".
// scryptHash() is used for all NEW passwords. verifyPw() also accepts the old
// sha256(pw+'debt_salt_2024') format (no ':' in the stored value) so existing
// installs aren't locked out; a successful legacy login is auto-upgraded to
// the new format by the caller.
function scryptHash(pw) {
  const salt = crypto.randomBytes(16).toString('hex');
  const hash = crypto.scryptSync(pw, salt, 64).toString('hex');
  return `${salt}:${hash}`;
}
function isLegacyHash(stored) { return typeof stored === 'string' && !stored.includes(':'); }
function legacyHashPw(pw) { return crypto.createHash('sha256').update(pw+'debt_salt_2024').digest('hex'); }
function verifyPw(pw, stored) {
  if (!stored) return false;
  if (isLegacyHash(stored)) return stored === legacyHashPw(pw);
  const [salt, hash] = stored.split(':');
  if (!salt || !hash) return false;
  const calc = crypto.scryptSync(pw, salt, 64);
  const expected = Buffer.from(hash, 'hex');
  if (calc.length !== expected.length) return false;
  return crypto.timingSafeEqual(calc, expected);
}
function hashPw(pw) { return scryptHash(pw); } // used only for setting a brand-new password
function randToken() { return crypto.randomBytes(16).toString('hex'); }

// FIX #6 — loginAttempts: cleaned by interval, not only on failed attempts
const loginAttempts = {};
setInterval(() => {
  const cutoff = Date.now() - 15*60*1000;
  for (const ip of Object.keys(loginAttempts)) {
    loginAttempts[ip] = loginAttempts[ip].filter(t => t > cutoff);
    if (!loginAttempts[ip].length) delete loginAttempts[ip];
  }
}, 5*60*1000);

// ═══ PHONE HELPERS ═══
function normPhone(p){ if(!p) return ''; const n=p.replace(/[\s\-().]/g,''); const digits=n.replace(/^\+/,'').replace(/^970|^972/,''); if(digits.replace(/\D/g,'').length<7) return ''; return /^\+?\d{7,15}$/.test(n) ? n : ''; }
function findByPhone(phone){
  const p=normPhone(phone);
  const variants=[p];
  if(p.startsWith('+970')) variants.push('0'+p.slice(4));
  if(p.startsWith('+972')) variants.push('0'+p.slice(4));
  if(p.startsWith('0') && p.length>=9) variants.push('+970'+p.slice(1), '+972'+p.slice(1));
  for(const v of variants){
    const c=dbGet('SELECT * FROM customers WHERE phone=?',[v]);
    if(c) return c;
  }
  return null;
}

// ═══ DB INIT ═══
async function initDB() {
  const SQL = await initSqlJs();
  if (!fs.existsSync(DB_PATH)) { await downloadBackupFromSupabase(); }
  db = fs.existsSync(DB_PATH) ? new SQL.Database(fs.readFileSync(DB_PATH)) : new SQL.Database();

  db.run(`
    CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
    CREATE TABLE IF NOT EXISTS customers (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      uuid TEXT UNIQUE, phone TEXT UNIQUE,
      name TEXT NOT NULL, status TEXT DEFAULT 'pending',
      category TEXT DEFAULT 'regular', max_debt REAL DEFAULT 0,
      notes TEXT DEFAULT '', personal_qr TEXT UNIQUE,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS transactions (
      id INTEGER PRIMARY KEY AUTOINCREMENT, customer_id INTEGER NOT NULL,
      type TEXT NOT NULL, amount REAL NOT NULL, description TEXT DEFAULT '',
      cat_id INTEGER DEFAULT NULL, created_by TEXT DEFAULT 'admin',
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS audit_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT, customer_id INTEGER,
      action TEXT NOT NULL, details TEXT,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS admin_devices (
      id INTEGER PRIMARY KEY AUTOINCREMENT, uuid TEXT UNIQUE NOT NULL,
      device_name TEXT DEFAULT 'جهاز', status TEXT DEFAULT 'pending',
      is_master INTEGER DEFAULT 0, created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS categories (
      id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL,
      icon TEXT DEFAULT '📦', created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS temp_tokens (
      token TEXT PRIMARY KEY, customer_id INTEGER NOT NULL,
      expires_at TEXT NOT NULL, used INTEGER DEFAULT 0
    );
    CREATE TABLE IF NOT EXISTS login_log (
      id INTEGER PRIMARY KEY AUTOINCREMENT, customer_id INTEGER,
      uuid TEXT, method TEXT, device TEXT DEFAULT '',
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS admin_messages (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      customer_id INTEGER DEFAULT NULL,
      message TEXT NOT NULL,
      is_global INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS customer_messages (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      customer_id INTEGER NOT NULL,
      message TEXT NOT NULL,
      is_read INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS admin_invites (
      code TEXT PRIMARY KEY,
      label TEXT DEFAULT '',
      role TEXT DEFAULT 'admin',
      perms TEXT DEFAULT '{}',
      used INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS push_subscriptions (
      id          INTEGER PRIMARY KEY AUTOINCREMENT,
      identity_id INTEGER NOT NULL,
      customer_id INTEGER NOT NULL,
      endpoint    TEXT NOT NULL UNIQUE,
      p256dh      TEXT NOT NULL,
      auth        TEXT NOT NULL,
      created_at  TEXT DEFAULT (datetime('now','localtime'))
    );
  `);

  // FIX #7 — remove unused admin_roles table; role/perms live in admin_devices
  // Migration: add role columns to existing devices
  try { db.run("ALTER TABLE admin_devices ADD COLUMN role TEXT DEFAULT 'admin'"); } catch(e){}
  try { db.run("ALTER TABLE admin_devices ADD COLUMN custom_label TEXT DEFAULT ''"); } catch(e){}
  try { db.run("ALTER TABLE admin_devices ADD COLUMN perms TEXT DEFAULT '{}'"); } catch(e){}
  // إضافة مباشرة لمدير من لوحة التحكم — كلمة سر خاصة فيه لحاله بدل كلمة السر المشتركة
  try { db.run("ALTER TABLE admin_devices ADD COLUMN password_hash TEXT DEFAULT NULL"); } catch(e){}

  // ═══ جداول النظام البنكي ═══
  db.run(`
    CREATE TABLE IF NOT EXISTS bank_files (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      src TEXT NOT NULL,
      tx_count INTEGER DEFAULT 0,
      total_recv REAL DEFAULT 0,
      total_paid REAL DEFAULT 0,
      added_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS bank_tx (
      id TEXT PRIMARY KEY,
      file_id TEXT NOT NULL,
      file_name TEXT DEFAULT '',
      src TEXT NOT NULL,
      name TEXT DEFAULT '',
      raw TEXT DEFAULT '',
      recv REAL DEFAULT NULL,
      paid REAL DEFAULT NULL,
      tx_date TEXT DEFAULT '',
      tx_time TEXT DEFAULT '',
      sort_ms INTEGER DEFAULT 0,
      inferred INTEGER DEFAULT 0,
      uploaded_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS bank_aliases (
      original_name TEXT NOT NULL,
      src TEXT NOT NULL DEFAULT '',
      alias TEXT NOT NULL,
      updated_at TEXT DEFAULT (datetime('now','localtime')),
      PRIMARY KEY (original_name, src)
    );
    CREATE TABLE IF NOT EXISTS bank_issues (
      id TEXT PRIMARY KEY,
      src TEXT DEFAULT '',
      file_id TEXT DEFAULT '',
      file_name TEXT DEFAULT '',
      row_label TEXT DEFAULT '',
      reason TEXT DEFAULT '',
      raw TEXT DEFAULT '',
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
    CREATE TABLE IF NOT EXISTS bank_manual (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      recv REAL DEFAULT NULL,
      paid REAL DEFAULT NULL,
      tx_date TEXT DEFAULT '',
      tx_time TEXT DEFAULT '',
      note TEXT DEFAULT '',
      sort_ms INTEGER DEFAULT 0,
      created_at TEXT DEFAULT (datetime('now','localtime'))
    );
  `);

  // Column migrations
  try { db.run("ALTER TABLE customers ADD COLUMN phone TEXT"); } catch(e){}
  try { db.run("ALTER TABLE customers ADD COLUMN personal_qr TEXT"); } catch(e){}
  try { db.run("ALTER TABLE transactions ADD COLUMN cat_id INTEGER DEFAULT NULL"); } catch(e){}

  // FIX #4 — add indexes for fast lookups
  db.run("CREATE INDEX IF NOT EXISTS idx_cust_phone ON customers(phone)");
  db.run("CREATE INDEX IF NOT EXISTS idx_cust_uuid  ON customers(uuid)");
  db.run("CREATE INDEX IF NOT EXISTS idx_tx_cust    ON transactions(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_banktx_file ON bank_tx(file_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_banktx_name ON bank_tx(name)");

  db.run("INSERT OR IGNORE INTO settings VALUES ('shop_name','المحل')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('shop_ip','')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('currency','شيكل')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('admin_password','')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('old_debt_days','30')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('shop_address','')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('shop_phone','')");
  db.run("INSERT OR IGNORE INTO settings VALUES ('shop_greeting','السلام عليكم ورحمة الله وبركاته 🌿')");

  // Bank ↔ customer linking columns
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN customer_id   INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN match_conf    TEXT DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN settled       INTEGER DEFAULT 0"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN settled_tx_id INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN customer_id   INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN match_conf    TEXT DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN settled       INTEGER DEFAULT 0"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN settled_tx_id INTEGER DEFAULT NULL"); } catch(e){}
  // bank_name: الاسم الحرفي للزبون كما يظهر في كشفات البنك (مرجع ثابت للمطابقة)
  try { db.run("ALTER TABLE customers ADD COLUMN bank_name TEXT DEFAULT NULL"); } catch(e){}
  db.run("CREATE INDEX IF NOT EXISTS idx_banktx_cust  ON bank_tx(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_bankman_cust ON bank_manual(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_cust_bankname ON customers(bank_name)");

  // ═══ السجل الدائم: ربط متعدد بين الزبون والأسماء البنكية ═══
  db.run(`
    CREATE TABLE IF NOT EXISTS bank_identity (
      id          INTEGER PRIMARY KEY AUTOINCREMENT,
      customer_id INTEGER NOT NULL,
      bank_name   TEXT    NOT NULL,
      src         TEXT    NOT NULL DEFAULT '',
      alias       TEXT    NOT NULL DEFAULT '',
      created_at  TEXT    DEFAULT (datetime('now','localtime')),
      updated_at  TEXT    DEFAULT (datetime('now','localtime')),
      UNIQUE(customer_id, bank_name)
    )
  `);
  db.run("CREATE INDEX IF NOT EXISTS idx_bankid_cust ON bank_identity(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_bankid_name ON bank_identity(bank_name)");

  // ═══ حسابات بنكية متعددة لكل مصدر (src) ═══
  db.run(`
    CREATE TABLE IF NOT EXISTS bank_accounts (
      id          TEXT PRIMARY KEY,
      src         TEXT NOT NULL,
      label       TEXT NOT NULL,
      owner_names TEXT DEFAULT '',
      is_default  INTEGER DEFAULT 0,
      created_at  TEXT DEFAULT (datetime('now','localtime'))
    )
  `);
  db.run("CREATE INDEX IF NOT EXISTS idx_bankacc_src ON bank_accounts(src)");
  try { db.run("ALTER TABLE bank_files ADD COLUMN account_id TEXT DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx    ADD COLUMN account_id TEXT DEFAULT NULL"); } catch(e){}
  db.run("CREATE INDEX IF NOT EXISTS idx_bankfiles_acc ON bank_files(account_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_banktx_acc    ON bank_tx(account_id)");

  // ترحيل لمرة واحدة: إنشاء حساب افتراضي لكل مصدر بنكي معروف، وربط
  // الملفات/الحركات القديمة (اللي ما إلها account_id بعد) فيه — بدون
  // أي فقدان بيانات، الحسابات الجديدة تُضاف فوق هذا الأساس.
  for (const [srcKey, srcLabel] of Object.entries(BANK_SRC_LABELS)) {
    let defAcc = dbGet("SELECT id FROM bank_accounts WHERE src=? AND is_default=1", [srcKey]);
    if (!defAcc) {
      const accId = 'acc_' + srcKey + '_default';
      dbRun("INSERT OR IGNORE INTO bank_accounts (id,src,label,is_default) VALUES(?,?,?,1)", [accId, srcKey, srcLabel]);
      defAcc = { id: accId };
    } else if (srcKey === 'palislam') {
      // تصحيح تسمية لمرة واحدة: الاسم القديم "فلسطين إسلام" صار "بنك فلسطين"
      dbRun("UPDATE bank_accounts SET label=? WHERE id=? AND label='فلسطين إسلام'", [srcLabel, defAcc.id]);
    }
    dbRun("UPDATE bank_files SET account_id=? WHERE src=? AND account_id IS NULL", [defAcc.id, srcKey]);
    dbRun("UPDATE bank_tx    SET account_id=? WHERE src=? AND account_id IS NULL", [defAcc.id, srcKey]);
  }

  // ═══ التجّار — تصنيف أسماء كـ"تاجر/محل" مع فئات قابلة للإدارة ═══
  db.run(`
    CREATE TABLE IF NOT EXISTS bank_merchant_categories (
      id   INTEGER PRIMARY KEY AUTOINCREMENT,
      name TEXT UNIQUE NOT NULL
    )
  `);
  db.run(`
    CREATE TABLE IF NOT EXISTS bank_merchants (
      name       TEXT PRIMARY KEY,
      category   TEXT DEFAULT NULL,
      note       TEXT DEFAULT '',
      created_at TEXT DEFAULT (datetime('now','localtime'))
    )
  `);
  const mCats = dbAll('SELECT id FROM bank_merchant_categories');
  if (!mCats.length) {
    ['بقالة عامة','مطعم / كافيه','خضار وفواكه','لحوم','مخبوزات','صيدلية','أخرى'].forEach(name => {
      try { dbRun('INSERT INTO bank_merchant_categories (name) VALUES (?)', [name]); } catch(e){}
    });
  }

  // ═══════════════════════════════════════════════════════════
  // ═══ نظام هويات الزبون (customer_identities) ═══════════════
  // ═══════════════════════════════════════════════════════════
  // كل "حساب" (customers) ممكن يضم أكثر من "هوية" (فرد بالعائلة) —
  // كل هوية إلها اسمها، رقم جوالها الخاص (فريد)، رمز PIN خاص فيها،
  // والجهاز (uuid) المرتبط فيها حاليًا. الحساب نفسه بيبقى صاحب
  // الدين/السقف/الملاحظات المشتركة بين كل الأفراد.
  db.run(`
    CREATE TABLE IF NOT EXISTS customer_identities (
      id           INTEGER PRIMARY KEY AUTOINCREMENT,
      customer_id  INTEGER NOT NULL,
      name         TEXT    NOT NULL,
      phone        TEXT    UNIQUE NOT NULL,
      pin_hash     TEXT    DEFAULT NULL,
      uuid         TEXT    UNIQUE DEFAULT NULL,
      is_primary   INTEGER DEFAULT 0,
      created_at   TEXT    DEFAULT (datetime('now','localtime'))
    )
  `);
  db.run("CREATE INDEX IF NOT EXISTS idx_identity_customer ON customer_identities(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_identity_phone    ON customer_identities(phone)");
  db.run("CREATE INDEX IF NOT EXISTS idx_identity_uuid     ON customer_identities(uuid)");
  db.run("CREATE INDEX IF NOT EXISTS idx_push_cust ON push_subscriptions(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_push_identity ON push_subscriptions(identity_id)");

  // ربط المعاملات والرسائل بالهوية اللي سوّتها (لمعرفة مين بالضبط من العائلة)
  try { db.run("ALTER TABLE transactions       ADD COLUMN identity_id INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE customer_messages  ADD COLUMN identity_id INTEGER DEFAULT NULL"); } catch(e){}

  // BUGFIX — admin_messages كانت تستخدم (is_global + customer_id) فقط لتمييز
  // نوع الرسالة، لكن "ردّ محادثة" و"إشعار خاص بزبون واحد" كانا يُخزَّنان بنفس
  // القيم بالضبط (is_global=0, customer_id=X)، فما كان فيه طريقة نفرّق بينهم.
  // النتيجة: زر "إشعار أعلى الصفحة" كان يحفظ الرسالة لكنها تظهر بالمحادثة
  // بدل البانر، أو لا تظهر بأي مكان حسب الفلتر. عمود kind يحسم هذا بوضوح:
  // 'global' = بانر لكل الزبائن، 'notice' = بانر لزبون واحد، 'chat' = رد محادثة.
  try { db.run("ALTER TABLE admin_messages ADD COLUMN kind TEXT DEFAULT NULL"); } catch(e){}
  db.run("UPDATE admin_messages SET kind='global' WHERE kind IS NULL AND is_global=1");
  db.run("UPDATE admin_messages SET kind='chat'   WHERE kind IS NULL AND is_global=0"); // السلوك القديم الفعلي كان يعرضها كمحادثة

  // ═══ ترحيل لمرة واحدة: نظام الهويات يستبدل نظام uuid/الزبون القديم ═══
  // بناءً على طلب صريح، يتم مسح كل الزبائن المسجّلين قبل هالتحديث ليبدأ
  // النظام بشكل نظيف مع آلية الهوية الجديدة (اسم مستخدم = رقم جوال، رمز PIN).
  const migrated = dbGet("SELECT value FROM settings WHERE key='migration_identities_v1'");
  if(!migrated?.value){
    dbBatch(()=>{
      dbRun('DELETE FROM transactions');
      dbRun('DELETE FROM customer_messages');
      dbRun('DELETE FROM admin_messages WHERE is_global=0');
      dbRun('DELETE FROM login_log');
      dbRun('DELETE FROM temp_tokens');
      dbRun('DELETE FROM customer_identities');
      dbRun('DELETE FROM customers');
      dbRun("INSERT OR REPLACE INTO settings VALUES('migration_identities_v1','done')");
      dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)',['migration','تفعيل نظام هويات الزبون — تم حذف كل الزبائن القدامى']);
    });
  }

  const cats = dbAll('SELECT id FROM categories');
  if (!cats.length) {
    [['لحوم','🥩'],['خضار','🥦'],['معلبات','🥫'],['مشروبات','🧃'],['خبز ومخبوزات','🍞'],['بقالة عامة','🛒'],['أخرى','📦']].forEach(([name,icon]) => {
      db.run('INSERT INTO categories (name,icon) VALUES (?,?)', [name, icon]);
    });
  }

  // ═══ مفاتيح VAPID لإشعارات Web Push ═══
  // تُولَّد مرة واحدة فقط وتُحفظ بجدول الإعدادات (لازم تبقى ثابتة، وإلا
  // كل اشتراكات الزبائن القديمة تصير غير صالحة بعد أي إعادة تشغيل)
  let vapidPub = dbGet("SELECT value FROM settings WHERE key='vapid_public'")?.value;
  let vapidPriv = dbGet("SELECT value FROM settings WHERE key='vapid_private'")?.value;
  if (!vapidPub || !vapidPriv) {
    const keys = webpush.generateVAPIDKeys();
    vapidPub = keys.publicKey; vapidPriv = keys.privateKey;
    dbRun("INSERT OR REPLACE INTO settings VALUES('vapid_public',?)", [vapidPub]);
    dbRun("INSERT OR REPLACE INTO settings VALUES('vapid_private',?)", [vapidPriv]);
    console.log('[push] تم توليد مفاتيح VAPID جديدة');
  }
  webpush.setVapidDetails('mailto:admin@example.com', vapidPub, vapidPriv);
  VAPID_PUBLIC_KEY = vapidPub;

  saveDB();
}

function dbAll(sql, p=[]) { const s=db.prepare(sql); s.bind(p); const r=[]; while(s.step()) r.push(s.getAsObject()); s.free(); return r; }
function dbGet(sql, p=[]) { return dbAll(sql,p)[0]||null; }
// FIX #3 — dbRun no longer calls saveDB() on every call.
// Use dbRunSave() when you need an immediate write (end of a user-facing request).
// Use dbRun() for intermediate steps inside a single request, then call saveDB() once.
function dbRun(sql, p=[]) { db.run(sql,p); }
function dbRunSave(sql, p=[]) { db.run(sql,p); saveDB(); }

// Batch helper: run multiple statements then save once
function dbBatch(fn) { fn(); saveDB(); }

// ═══ إرسال إشعار Push لكل أجهزة الزبون المشترك بها (قد يكون أكثر من جهاز/فرد) ═══
async function sendPushToCustomer(customerId, title, body, url) {
  const subs = dbAll('SELECT * FROM push_subscriptions WHERE customer_id=?', [customerId]);
  if (!subs.length) return;
  const payload = JSON.stringify({ title, body, url: url || '/join' });
  for (const s of subs) {
    const subscription = { endpoint: s.endpoint, keys: { p256dh: s.p256dh, auth: s.auth } };
    try {
      await webpush.sendNotification(subscription, payload);
    } catch (e) {
      // 404/410 = الاشتراك لم يعد صالحاً (المستخدم عطّل الإذن أو أزال التطبيق) — ننظفه
      if (e.statusCode === 404 || e.statusCode === 410) {
        dbRunSave('DELETE FROM push_subscriptions WHERE endpoint=?', [s.endpoint]);
      } else {
        console.warn('[push] فشل إرسال إشعار:', e.message);
      }
    }
  }
}

// SSE
let sse=[];
app.get('/events',(req,res)=>{
  res.setHeader('Content-Type','text/event-stream');
  res.setHeader('Cache-Control','no-cache');
  res.setHeader('Connection','keep-alive');
  res.flushHeaders();
  const c={res,id:Date.now()}; sse.push(c);
  res.write('data: {"type":"connected"}\n\n');
  req.on('close',()=>{ sse=sse.filter(x=>x.id!==c.id); });
});
function push(d){ sse.forEach(c=>{ try{c.res.write(`data: ${JSON.stringify(d)}\n\n`);}catch{} }); try{ custFeedPush(d); }catch{} }

// ═══ بثّ مفلتر للزبائن (يُستخدم عبر الوسيط بدل /events الخام) ═══
// /events الأصلي يبثّ أحداث كل الزبائن؛ هنا لا يصل الزبون إلا ما يخصّه.
let custFeeds = [];
function custEventFor(d, custId){
  const mine = x => x != null && String(x) === String(custId);
  switch (d.type) {
    case 'customer_status_changed': return mine(d.customerId) ? { type: d.type, customerId: d.customerId, status: d.status } : null;
    case 'settings_updated': return { type: d.type };
    case 'new_message':
      if (d.kind === 'global') return { type: d.type, kind: d.kind, message: d.message };
      return mine(d.customer_id) ? { type: d.type, kind: d.kind, customer_id: d.customer_id, message: d.message } : null;
    case 'message_updated': case 'message_deleted': return { type: d.type };
    case 'admin_added_transaction': return mine(d.customerId) ? { type: d.type, customerId: d.customerId, transaction: d.transaction } : null;
    case 'transaction_deleted': return mine(d.customerId) ? { type: d.type, customerId: d.customerId, transactionId: d.transactionId } : null;
    default: return null;
  }
}
function custFeedPush(d){
  custFeeds.forEach(f => {
    try {
      const ident = dbGet('SELECT customer_id FROM customer_identities WHERE uuid=?', [f.uuid]);
      if (!ident) return;
      const ev = custEventFor(d, ident.customer_id);
      if (ev) f.res.write(`data: ${JSON.stringify(ev)}\n\n`);
    } catch (e) {}
  });
}
app.get('/customer-events', (req, res) => {
  const uuid = String(req.query.uuid || '').slice(0, 200);
  res.setHeader('Content-Type', 'text/event-stream');
  res.setHeader('Cache-Control', 'no-cache');
  res.setHeader('Connection', 'keep-alive');
  res.flushHeaders();
  const f = { res, uuid, id: Date.now() + Math.random() };
  custFeeds.push(f);
  res.write('data: {"type":"connected"}\n\n');
  const ka = setInterval(() => { try { res.write(': ping\n\n'); } catch (e) {} }, 20000);
  req.on('close', () => { clearInterval(ka); custFeeds = custFeeds.filter(x => x.id !== f.id); });
});


// ═══ SHORT CUSTOMER URL ═══
app.get('/join',(req,res)=>{ res.sendFile(path.join(__dirname,'public','customer.html')); });
// SECURITY FIX — the sticker permalink now uses the unguessable personal_qr
// token instead of the sequential numeric customer id.
app.get('/c/:pqr',(req,res)=>{ res.sendFile(path.join(__dirname,'public','customer.html')); });

// FIX #5 — /api/c/:id: strip sensitive fields (phone, uuid, personal_qr)
// SECURITY FIX — was keyed by the sequential numeric id (GET /api/c/1, /2, /3...
// let anyone enumerate every customer's name + debt with zero auth). Now keyed
// by the random personal_qr token, and stays view-only — it deliberately does
// NOT link/authenticate the requesting device to the account.
app.get('/api/c/:pqr',(req,res)=>{
  const row = dbGet(`SELECT c.id, c.name, c.status,
    COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt
    FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id
    WHERE c.personal_qr=? GROUP BY c.id`, [req.params.pqr]);
  res.json(row||null);
});

function getIP(){ const i=os.networkInterfaces(); const all=[]; for(const n of Object.keys(i)) for(const x of i[n]) if(x.family==='IPv4'&&!x.internal) all.push(x.address); return all.find(a=>a.startsWith('192.168.1.'))||all.find(a=>a.startsWith('192.168.'))||all.find(a=>a.startsWith('10.'))||all.find(a=>a.startsWith('172.'))||all[0]||'localhost'; }
function getHostname(){ return os.hostname().toLowerCase(); }
// الرابط العام الافتراضي لرموز QR — يُستخدم إذا لم يُضبط شيء آخر.
// يمكن تجاوزه بمتغير البيئة PUBLIC_URL، أو بإدخال رابط كامل في إعداد
// "عنوان الشبكة" داخل لوحة التحكم (مثال: https://example.com).
const DEFAULT_PUBLIC_URL = 'https://debt-manager-rsu6.onrender.com';

function getQRBase(){
  const saved=dbGet("SELECT value FROM settings WHERE key='shop_ip'")?.value?.trim();
  // إذا أدخل المستخدم رابطاً كاملاً بالإعدادات، يُستخدم كما هو (بدون إضافة منفذ)
  if(saved && /^https?:\/\//i.test(saved)) return saved.replace(/\/+$/,'');
  // متغير بيئة (مفيد على Render وغيره)
  const envUrl=(process.env.PUBLIC_URL||'').trim();
  if(envUrl) return envUrl.replace(/\/+$/,'');
  // الافتراضي: الرابط العام — يعمل من أي مكان وليس على الشبكة المحلية فقط
  if(DEFAULT_PUBLIC_URL) return DEFAULT_PUBLIC_URL.replace(/\/+$/,'');
  // احتياطي: السلوك المحلي القديم
  if(saved) return `http://${saved}:3000`;
  return `http://${getIP()}:3000`;
}
function getBaseUrl(){
  const saved=dbGet("SELECT value FROM settings WHERE key='shop_ip'")?.value?.trim();
  if(saved) return `http://${saved}:3000`;
  return `http://${getHostname()}:3000`;
}

// ═══════════════════════════════════════════════════════════
// ═══ PERMISSION MIDDLEWARE ══════════════════════════════════
// ═══════════════════════════════════════════════════════════

// يرجع الهوية (identity) المرتبطة بهاد الـuuid إذا كانت فعلاً تخص هاد الحساب
function getOwnerIdentity(custUuid, customerId){
  if(!custUuid) return null;
  return dbGet('SELECT * FROM customer_identities WHERE uuid=? AND customer_id=?',[custUuid, customerId]);
}

function hasPerm(uuid, perm) {
  const perms = getDevicePerms(uuid);
  if (!perms) return false;
  if (perms.is_master) return true;
  return !!perms[perm];
}

function requirePerm(perm) {
  return (req, res, next) => {
    // SECURITY FIX — removed the previous `created_by === 'customer'` bypass.
    // It allowed ANY request (including GET requests carrying a JSON body) to
    // skip authorization entirely just by including {"created_by":"customer"}
    // in the body — defeating the whole permission system. Customer
    // self-service actions have their own dedicated routes/ownership checks
    // (see /api/transactions and /api/customer-messages) and must never be
    // routed through admin-only PERM middleware.
    const uuid = req.headers['x-device-uuid'] || req.body?.device_uuid || req.query?.device_uuid;
    if (!uuid) return res.status(401).json({ error: 'غير مصرح — معرّف الجهاز مفقود', perm });
    if (!hasPerm(uuid, perm)) return res.status(403).json({ error: `ليس لديك صلاحية: ${perm}`, perm });
    next();
  };
}

// إدارة المديرين أنفسهم (إضافة/موافقة/رفض/حذف/تعديل صلاحيات) محصورة بالجهاز
// الرئيسي فقط — حتى لو جهاز تاني معه صلاحية manage_devices، ما يقدر يغيّر
// أجهزة إدارية تانية أو يمنح نفسه صلاحيات إضافية.
function requireMaster(req, res, next) {
  const uuid = req.headers['x-device-uuid'] || req.body?.device_uuid || req.query?.device_uuid;
  if (!uuid) return res.status(401).json({ error: 'غير مصرح — معرّف الجهاز مفقود' });
  const dev = dbGet("SELECT is_master FROM admin_devices WHERE uuid=? AND status='approved'", [uuid]);
  if (!dev || !dev.is_master) return res.status(403).json({ error: 'هذا الإجراء مخصّص للمدير الرئيسي فقط' });
  next();
}

const PERM = {
  VIEW_DASH:       requirePerm('view_dash'),
  VIEW_CUSTS:      requirePerm('view_custs'),
  ADD_DEBT:        requirePerm('add_debt'),
  ADD_PAYMENT:     requirePerm('add_payment'),
  EDIT_CUST:       requirePerm('edit_cust'),
  DELETE_CUST:     requirePerm('delete_cust'),
  APPROVE_CUSTS:   requirePerm('approve_custs'),
  VIEW_BANK:       requirePerm('view_bank'),
  EDIT_BANK:       requirePerm('edit_bank'),
  MANAGE_DEVICES:  requirePerm('manage_devices'),
  MANAGE_SETTINGS: requirePerm('manage_settings'),
  VIEW_REPORTS:    requirePerm('view_reports'),
  SEND_MSGS:       requirePerm('send_msgs'),
  // FIX #2 — dedicated permission for deleting transactions
  DELETE_TX:       requirePerm('delete_tx'),
};

// ═══ SETTINGS ═══
// FIX #1 — GET /api/settings strips admin_password before responding
app.get('/api/settings',(req,res)=>{
  const s={};
  dbAll('SELECT key,value FROM settings').forEach(r=>{ if(r.key!=='admin_password') s[r.key]=r.value; });
  res.json(s);
});

// SECURITY FIX — whitelist of settings keys the client is allowed to write.
// Previously any key sent in the body (including arbitrary attacker-chosen
// keys) was inserted straight into the settings table.
const ALLOWED_SETTINGS_KEYS = new Set([
  'shop_name','shop_ip','currency','old_debt_days','shop_address','shop_phone','shop_greeting'
]);
app.put('/api/settings', PERM.MANAGE_SETTINGS, (req,res)=>{
  dbBatch(() => {
    Object.entries(req.body).forEach(([k,v])=>{ if(ALLOWED_SETTINGS_KEYS.has(k)) dbRun('INSERT OR REPLACE INTO settings VALUES(?,?)',[k,v]); });
  });
  push({type:'settings_updated'});
  res.json({success:true});
});
app.get('/api/ip',(req,res)=>res.json({ip:getIP()}));

// ═══ ADMIN AUTH ═══
app.get('/api/admin/status',(req,res)=>{
  const pw=dbGet("SELECT value FROM settings WHERE key='admin_password'");
  res.json({hasPassword:!!(pw?.value?.length), hasMaster:!!dbGet("SELECT id FROM admin_devices WHERE is_master=1")});
});
app.post('/api/admin/setup',(req,res)=>{
  const {password,device_name,uuid}=req.body;
  if(!password||password.length<4) return res.status(400).json({error:'كلمة المرور 4 أحرف على الأقل'});
  const pw=dbGet("SELECT value FROM settings WHERE key='admin_password'");
  if(pw?.value?.length) return res.status(400).json({error:'النظام مُهيّأ مسبقاً'});
  dbBatch(()=>{
    dbRun("INSERT OR REPLACE INTO settings VALUES('admin_password',?)",[hashPw(password)]);
    const ex=dbGet('SELECT id FROM admin_devices WHERE uuid=?',[uuid]);
    if(ex) dbRun('UPDATE admin_devices SET status=?,is_master=1,device_name=? WHERE uuid=?',['approved',device_name||'لاب توب المحل',uuid]);
    else dbRun('INSERT INTO admin_devices (uuid,device_name,status,is_master) VALUES(?,?,?,1)',[uuid,device_name||'لاب توب المحل','approved']);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)',['setup','إعداد النظام: '+(device_name||'')]);
  });
  res.json({success:true});
});
app.post('/api/admin/login',(req,res)=>{
  const {password,uuid,device_name}=req.body;
  const ip=req.ip||req.connection.remoteAddress||'unknown';
  const now=Date.now(); const window=15*60*1000; const maxAttempts=10;
  if(!loginAttempts[ip]) loginAttempts[ip]=[];
  loginAttempts[ip]=loginAttempts[ip].filter(t=>now-t<window);
  if(loginAttempts[ip].length>=maxAttempts) return res.status(429).json({error:'محاولات كثيرة — انتظر 15 دقيقة'});

  // ١) مديرون أُضيفوا مباشرة من اللوحة بكلمة سر خاصة فيهم لحالهم — تُفحص أولاً
  const individualDevices = dbAll("SELECT * FROM admin_devices WHERE password_hash IS NOT NULL AND password_hash != ''");
  for (const dev of individualDevices) {
    if (verifyPw(password, dev.password_hash)) {
      if (dev.uuid === uuid) {
        return res.json({ success:true, status:'approved', is_master:!!dev.is_master });
      }
      if (dev.uuid.startsWith('mgr_')) {
        // أول تسجيل دخول لهذا الحساب — يُربط بهذا الجهاز الفعلي تلقائياً بدون انتظار موافقة
        dbBatch(()=>{
          dbRun('UPDATE admin_devices SET uuid=?, device_name=? WHERE uuid=?',
            [uuid, device_name || dev.device_name, dev.uuid]);
          dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)', ['claim_manager', `ربط حساب مدير: ${dev.custom_label||dev.device_name}`]);
        });
        return res.json({ success:true, status:'approved', is_master:false });
      }
      // كلمة السر هاي مربوطة بجهاز تاني مختلف مسبقاً — منع مشاركة نفس الحساب من أكثر من جهاز
      loginAttempts[ip].push(now);
      return res.status(401).json({ error:'هذا الحساب مربوط بجهاز آخر مسبقاً' });
    }
  }

  // ٢) الطريقة القديمة: كلمة السر المشتركة + انتظار موافقة الجهاز
  const pw=dbGet("SELECT value FROM settings WHERE key='admin_password'");
  if(!pw?.value) return res.status(400).json({error:'النظام غير مُهيّأ'});
  if(!verifyPw(password, pw.value)){ loginAttempts[ip].push(now); return res.status(401).json({error:'كلمة المرور غير صحيحة'}); }
  // SECURITY FIX — transparently upgrade legacy sha256 hashes to scrypt on successful login
  if(isLegacyHash(pw.value)) dbRunSave("UPDATE settings SET value=? WHERE key='admin_password'",[scryptHash(password)]);
  const dev=dbGet('SELECT * FROM admin_devices WHERE uuid=?',[uuid]);
  if(dev){ if(dev.status==='approved') return res.json({success:true,status:'approved',is_master:dev.is_master}); return res.json({success:false,status:dev.status}); }
  dbBatch(()=>{
    dbRun('INSERT INTO admin_devices (uuid,device_name,status,is_master) VALUES(?,?,?,0)',[uuid,device_name||'جهاز جديد','pending']);
  });
  push({type:'new_admin_device',device:{uuid,device_name:device_name||'جهاز جديد',status:'pending'}});
  res.json({success:false,status:'pending'});
});
app.get('/api/admin/device/:uuid',(req,res)=>{ const d=dbGet('SELECT * FROM admin_devices WHERE uuid=?',[req.params.uuid]); res.json(d||{status:'not_found'}); });
app.put('/api/admin/devices/:uuid/approve', requireMaster, (req,res)=>{
  dbBatch(()=>{
    dbRun("UPDATE admin_devices SET status='approved' WHERE uuid=?",[req.params.uuid]);
    const d=dbGet('SELECT * FROM admin_devices WHERE uuid=?',[req.params.uuid]);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)',['approve_device','قبول جهاز: '+(d?.device_name||'')]);
  });
  push({type:'admin_device_status',uuid:req.params.uuid,status:'approved'});
  res.json({success:true});
});
app.put('/api/admin/devices/:uuid/reject', requireMaster, (req,res)=>{
  dbRunSave("UPDATE admin_devices SET status='rejected' WHERE uuid=?",[req.params.uuid]);
  push({type:'admin_device_status',uuid:req.params.uuid,status:'rejected'});
  res.json({success:true});
});
app.delete('/api/admin/devices/:uuid', requireMaster, (req,res)=>{ dbRunSave('DELETE FROM admin_devices WHERE uuid=? AND is_master=0',[req.params.uuid]); res.json({success:true}); });
app.put('/api/admin/password', PERM.MANAGE_SETTINGS, (req,res)=>{
  const {old_password,new_password}=req.body;
  const pw=dbGet("SELECT value FROM settings WHERE key='admin_password'");
  if(!verifyPw(old_password, pw.value)) return res.status(401).json({error:'كلمة المرور القديمة غير صحيحة'});
  if(!new_password||new_password.length<4) return res.status(400).json({error:'كلمة المرور قصيرة'});
  dbRunSave("UPDATE settings SET value=? WHERE key='admin_password'",[hashPw(new_password)]);
  res.json({success:true});
});

// ═══ CUSTOMERS ═══
// NOTE: static sub-routes BEFORE /:id to prevent Express matching "manual"/"pending" as an id
app.get('/api/customers', PERM.VIEW_CUSTS, (req,res)=>res.json(dbAll(`
  SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt,
    MAX(t.created_at) AS last_tx
  FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id GROUP BY c.id ORDER BY total_debt DESC`)));

// FIX #8 — static routes first
app.get('/api/customers/pending', PERM.APPROVE_CUSTS, (req,res)=>res.json(dbAll("SELECT * FROM customers WHERE status='pending' ORDER BY created_at DESC")));

app.get('/api/customers/old-debts', PERM.VIEW_REPORTS, (req,res)=>{
  const days=parseInt(dbGet("SELECT value FROM settings WHERE key='old_debt_days'")?.value||30);
  res.json(dbAll(`
    SELECT c.name, c.id, c.phone,
      COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt,
      MIN(t.created_at) AS oldest_tx,
      CAST(julianday('now','localtime') - julianday(MIN(t.created_at)) AS INTEGER) AS days_old
    FROM customers c JOIN transactions t ON t.customer_id=c.id
    WHERE c.status='approved'
    GROUP BY c.id
    HAVING total_debt > 0 AND days_old > ?
    ORDER BY days_old DESC`,[days]));
});

// REMOVED — استُبدلا بـ GET /api/customer-identity/whoami (تعرّف عبر uuid
// الهوية) ونظام تسجيل الدخول بالهوية (رقم جوال + PIN). البحث برقم الجوال
// وحده صار غير آمن كافٍ للدخول تحت نظام الهويات المتعددة.

// SECURITY FIX #4 — pqr lookup: strip sensitive fields (uuid, phone)
app.get('/api/customers/pqr/:pqr',(req,res)=>{
  const c=dbGet(`SELECT c.id, c.name, c.status, c.category, c.max_debt, c.notes, c.created_at,
    COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt
    FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.personal_qr=? GROUP BY c.id`,[req.params.pqr]);
  if(!c) return res.json(null);
  res.json(c);
});

// REMOVED — نظام الرابط المؤقت (temp_tokens) استُبدل بالكامل بنظام هويات
// الزبون (customer_identities) القائم على رقم الجوال + PIN. ربط جهاز جديد
// يصير الآن حصرًا عبر: (1) تسجيل ذاتي أول مرة، أو (2) دخول برقم+رمز حالي،
// أو (3) الأدمن يعيد تعيين رمز الهوية من لوحة التحكم.

// FIX #2 — GET /api/customers/:id: admin OR owner only
app.get('/api/customers/:id',(req,res)=>{
  const adminUuid = req.headers['x-device-uuid'] || req.query.device_uuid;
  const custUuid  = req.headers['x-customer-uuid'] || req.query.customer_uuid;
  const isAdmin   = adminUuid && hasPerm(adminUuid,'view_custs');
  const isOwner   = !!getOwnerIdentity(custUuid, req.params.id);
  if(!isAdmin && !isOwner) return res.status(403).json({error:'غير مصرح'});
  res.json(dbGet(`
    SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt
    FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.id=? GROUP BY c.id`,[req.params.id]));
});

app.post('/api/customers', rlRegister, (req,res)=>{
  const {uuid}=req.body;
  const phone=normPhone(req.body.phone);
  // ── تنسيق الاسم والتحقق منه
  const nameFmt = formatProperName(req.body.name);
  if(!nameFmt.ok) return res.status(400).json({error: nameFmt.error});
  const name = nameFmt.value;
  if(!phone) return res.status(400).json({error:'رقم الجوال مطلوب'});
  if(!uuid) return res.status(400).json({error:'معرّف الجهاز مفقود'});
  const pinCheck = validatePin(req.body.pin);
  if(!pinCheck.ok) return res.status(400).json({error: pinCheck.error});

  const existingIdentity = dbGet('SELECT * FROM customer_identities WHERE phone=?',[phone]);
  if(existingIdentity) return res.status(400).json({error:'رقم الجوال مسجّل مسبقاً — سجّل دخول برقمك ورمزك'});

  const pqr=randToken();
  let customerId;
  dbBatch(()=>{
    // الحساب: يحمل الاسم/الجوال كنسخة معروضة (تُبقي شاشات الأدمن وربط
    // كشوفات البنك تعمل بدون تغيير)، بينما هوية التحقق الفعلية بجدول
    // customer_identities المنفصل.
    dbRun('INSERT INTO customers (uuid,phone,name,status,personal_qr) VALUES(?,?,?,?,?)',[uuid,phone,name,'pending',pqr]);
    const c=dbGet('SELECT * FROM customers WHERE personal_qr=?',[pqr]);
    customerId=c.id;
    dbRun('INSERT INTO customer_identities (customer_id,name,phone,pin_hash,uuid,is_primary) VALUES(?,?,?,?,?,1)',
      [customerId, name, phone, scryptHash(req.body.pin), uuid]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[customerId,'register',`تسجيل جديد: ${name} - ${phone}`]);
    dbRun('INSERT INTO login_log (customer_id,uuid,method) VALUES(?,?,?)',[customerId,uuid,'register']);
  });
  const customer=dbGet(`SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.id=? GROUP BY c.id`,[customerId]);
  const identity=dbGet('SELECT id,name,phone,is_primary FROM customer_identities WHERE customer_id=? AND phone=?',[customerId,phone]);
  push({type:'new_customer_request',customer});
  res.json({customer,identity,isNew:true});
});

// ═══ تسجيل الدخول بالهوية (رقم الجوال + PIN) — لجهاز غريب/جديد ═══
app.post('/api/customer-identity/login', rlIdentityLogin, (req,res)=>{
  const phone=normPhone(req.body.phone);
  const {pin,uuid}=req.body;
  if(!phone||!pin) return res.status(400).json({error:'رقم الجوال والرمز مطلوبان'});
  if(!uuid) return res.status(400).json({error:'معرّف الجهاز مفقود'});
  const identity=dbGet('SELECT * FROM customer_identities WHERE phone=?',[phone]);
  if(!identity) return res.status(404).json({error:'رقم الجوال غير مسجّل'});
  if(!identity.pin_hash){
    // هوية أضافها الأدمن (أو أُعيد تعيين رمزها) ولسا ما حدّدت رمزها — هذا
    // هو المسار الوحيد لربط جهاز جديد، وهو حصرًا بعد إجراء من الأدمن
    return res.status(409).json({error:'لسا ما حددت رمزك — لازم تحدده أول مرة', needsPinSetup:true, identityId:identity.id});
  }
  if(!verifyPw(pin, identity.pin_hash)) return res.status(401).json({error:'الرمز غير صحيح'});
  // SECURITY — الدخول لا يُبدّل الجهاز المرتبط ذاتيًا. لازم الـUUID يطابق
  // الجهاز المسجَّل فعليًا لهاي الهوية بالضبط؛ غير هيك الرمز وحده مو كافي،
  // ولازم الزبون يرجع لصاحب المحل يعيد تعيين رمزه من جهازه الجديد.
  if(identity.uuid !== uuid){
    return res.status(403).json({error:'هذا الجهاز غير مسجّل لهذه الهوية — راجع صاحب المحل لربط جهازك', deviceMismatch:true});
  }
  dbRunSave('INSERT INTO login_log (customer_id,uuid,method) VALUES(?,?,?)',[identity.customer_id,uuid,'identity_login']);
  const customer=dbGet(`SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.id=? GROUP BY c.id`,[identity.customer_id]);
  res.json({success:true, customer, identity:{id:identity.id,name:identity.name,phone:identity.phone}});
});

// ═══ تحديد رمز PIN لأول مرة (هوية أضافها الأدمن بدون رمز) ═══
app.post('/api/customer-identity/set-pin', rlIdentityLogin, (req,res)=>{
  const phone=normPhone(req.body.phone);
  const {pin,uuid}=req.body;
  if(!phone||!uuid) return res.status(400).json({error:'بيانات ناقصة'});
  const identity=dbGet('SELECT * FROM customer_identities WHERE phone=?',[phone]);
  if(!identity) return res.status(404).json({error:'رقم الجوال غير مسجّل'});
  if(identity.pin_hash) return res.status(400).json({error:'هذه الهوية لديها رمز بالفعل — سجّل دخول عادي'});
  const pinCheck = validatePin(pin);
  if(!pinCheck.ok) return res.status(400).json({error: pinCheck.error});
  dbRunSave('UPDATE customer_identities SET pin_hash=?, uuid=? WHERE id=?',[scryptHash(pin), uuid, identity.id]);
  dbRunSave('INSERT INTO login_log (customer_id,uuid,method) VALUES(?,?,?)',[identity.customer_id,uuid,'identity_setpin']);
  const customer=dbGet(`SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.id=? GROUP BY c.id`,[identity.customer_id]);
  res.json({success:true, customer, identity:{id:identity.id,name:identity.name,phone:identity.phone}});
});

// ═══ "أهلاً [الاسم]" — التعرف على الهوية المرتبطة بهذا الجهاز حاليًا ═══
app.get('/api/customer-identity/whoami',(req,res)=>{
  const uuid=req.headers['x-customer-uuid']||req.query.uuid;
  if(!uuid) return res.json(null);
  const identity=dbGet('SELECT * FROM customer_identities WHERE uuid=?',[uuid]);
  if(!identity) return res.json(null);
  const customer=dbGet(`SELECT c.*, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.id=? GROUP BY c.id`,[identity.customer_id]);
  if(!customer) return res.json(null);
  const siblingCount=dbGet('SELECT COUNT(*) AS n FROM customer_identities WHERE customer_id=?',[identity.customer_id]).n;
  res.json({customer, identity:{id:identity.id,name:identity.name,phone:identity.phone}, hasMultipleIdentities: siblingCount>1});
});

// ═══ عرض أفراد الحساب من جهة الزبون (عرض فقط، بدون كشف أرقام جوال الآخرين) ═══
app.get('/api/customer-identity/household',(req,res)=>{
  const uuid=req.headers['x-customer-uuid']||req.query.uuid;
  const requester=dbGet('SELECT * FROM customer_identities WHERE uuid=?',[uuid]);
  if(!requester) return res.status(401).json({error:'غير مصرح'});
  const list=dbAll('SELECT id,name,is_primary FROM customer_identities WHERE customer_id=? ORDER BY is_primary DESC, id ASC',[requester.customer_id]);
  res.json(list.map(i=>({...i, isYou: i.id===requester.id})));
});

// ═══════════════════════════════════════════════════════════
// ═══ إشعارات Web Push (تصل حتى لو التطبيق مقفول) ═══════════
// ═══════════════════════════════════════════════════════════

// المفتاح العام مطلوب بالمتصفح لإنشاء اشتراك — آمن للنشر (عكس المفتاح الخاص)
app.get('/api/push/vapid-public-key', (req,res)=>{
  res.json({ key: VAPID_PUBLIC_KEY });
});

// تسجيل اشتراك جهاز جديد (يُستدعى بعد موافقة المستخدم على إذن الإشعارات)
app.post('/api/push/subscribe', (req,res)=>{
  const uuid = req.headers['x-customer-uuid'] || req.body?.customer_uuid;
  if(!uuid) return res.status(401).json({error:'غير مصرح — معرّف الجهاز مفقود'});
  const identity = dbGet('SELECT * FROM customer_identities WHERE uuid=?',[uuid]);
  if(!identity) return res.status(404).json({error:'الهوية غير موجودة'});
  const sub = req.body.subscription || req.body;
  const endpoint = sub?.endpoint;
  const p256dh = sub?.keys?.p256dh;
  const auth = sub?.keys?.auth;
  if(!endpoint || !p256dh || !auth) return res.status(400).json({error:'بيانات الاشتراك ناقصة'});
  dbRunSave(
    'INSERT OR REPLACE INTO push_subscriptions (identity_id,customer_id,endpoint,p256dh,auth) VALUES(?,?,?,?,?)',
    [identity.id, identity.customer_id, endpoint, p256dh, auth]
  );
  res.json({success:true});
});

// إلغاء اشتراك (مثلاً لما المستخدم يعطّل الإشعارات يدوياً)
app.post('/api/push/unsubscribe', (req,res)=>{
  const { endpoint } = req.body || {};
  if(endpoint) dbRunSave('DELETE FROM push_subscriptions WHERE endpoint=?', [endpoint]);
  res.json({success:true});
});

// ═══ إدارة الأفراد (هويات الحساب) — حصرًا من الأدمن ═══
app.get('/api/customers/:id/identities', PERM.EDIT_CUST, (req,res)=>{
  res.json(dbAll('SELECT id,name,phone,is_primary,uuid,created_at, (pin_hash IS NOT NULL) AS has_pin FROM customer_identities WHERE customer_id=? ORDER BY is_primary DESC, id ASC',[req.params.id]));
});
app.post('/api/customers/:id/identities', PERM.EDIT_CUST, (req,res)=>{
  const nameFmt = formatProperName(req.body.name);
  if(!nameFmt.ok) return res.status(400).json({error: nameFmt.error});
  const phone=normPhone(req.body.phone);
  if(!phone) return res.status(400).json({error:'رقم الجوال مطلوب'});
  // الأدمن يحدد رمز الفرد مباشرة عند الإضافة (يقدر يدخل فورًا)
  const pinCheck = validatePin(req.body.pin);
  if(!pinCheck.ok) return res.status(400).json({error: pinCheck.error});
  const cust=dbGet('SELECT id FROM customers WHERE id=?',[req.params.id]);
  if(!cust) return res.status(404).json({error:'الحساب غير موجود'});
  const existing=dbGet('SELECT id FROM customer_identities WHERE phone=?',[phone]);
  if(existing) return res.status(400).json({error:'رقم الجوال مستخدم لهوية أخرى بالفعل'});
  dbBatch(()=>{
    dbRun('INSERT INTO customer_identities (customer_id,name,phone,pin_hash,is_primary) VALUES(?,?,?,?,0)',[req.params.id, nameFmt.value, phone, scryptHash(req.body.pin)]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'add_identity',`إضافة فرد: ${nameFmt.value} - ${phone}`]);
  });
  res.json({success:true});
});
app.delete('/api/customers/:id/identities/:identityId', PERM.EDIT_CUST, (req,res)=>{
  const identity=dbGet('SELECT * FROM customer_identities WHERE id=? AND customer_id=?',[req.params.identityId, req.params.id]);
  if(!identity) return res.status(404).json({error:'الهوية غير موجودة'});
  const count=dbGet('SELECT COUNT(*) AS n FROM customer_identities WHERE customer_id=?',[req.params.id]).n;
  if(count<=1) return res.status(400).json({error:'لازم يبقى فرد واحد على الأقل بالحساب'});
  dbBatch(()=>{
    dbRun('DELETE FROM customer_identities WHERE id=?',[req.params.identityId]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'remove_identity',`حذف فرد: ${identity.name} - ${identity.phone}`]);
  });
  res.json({success:true});
});
app.put('/api/customers/:id/identities/:identityId/reset-pin', PERM.EDIT_CUST, (req,res)=>{
  const identity=dbGet('SELECT * FROM customer_identities WHERE id=? AND customer_id=?',[req.params.identityId, req.params.id]);
  if(!identity) return res.status(404).json({error:'الهوية غير موجودة'});
  dbBatch(()=>{
    dbRun('UPDATE customer_identities SET pin_hash=NULL, uuid=NULL WHERE id=?',[req.params.identityId]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'reset_identity_pin',`إعادة تعيين رمز: ${identity.name}`]);
  });
  res.json({success:true});
});

// ═══ ADD CUSTOMER MANUALLY (admin) ═══
app.post('/api/customers/manual', PERM.EDIT_CUST, (req,res)=>{
  const {phone,category,notes,max_debt}=req.body;
  // ── تنسيق الاسم والتحقق منه (customers.name — الإضافة اليدوية من الأدمن)
  const nameFmt = formatProperName(req.body.name);
  if(!nameFmt.ok) return res.status(400).json({error: nameFmt.error});
  const name = nameFmt.value;
  if(!phone) return res.status(400).json({error:'رقم الجوال مطلوب — لازم لإنشاء أول هوية دخول للحساب'});
  const existingCustPhone=dbGet('SELECT id FROM customers WHERE phone=?',[phone]);
  if(existingCustPhone) return res.status(400).json({error:'رقم الجوال مستخدم لحساب آخر'});
  const existingIdentity=dbGet('SELECT id FROM customer_identities WHERE phone=?',[phone]);
  if(existingIdentity) return res.status(400).json({error:'رقم الجوال مستخدم لهوية أخرى بالفعل'});
  const pqr=randToken();
  let customerId;
  dbBatch(()=>{
    dbRun('INSERT INTO customers (name,phone,status,category,notes,max_debt,personal_qr) VALUES(?,?,?,?,?,?,?)',
      [name, phone, 'approved', category||'regular', notes||'', parseFloat(max_debt)||0, pqr]);
    const c=dbGet('SELECT * FROM customers WHERE personal_qr=?',[pqr]);
    customerId=c.id;
    // بدون pin_hash — الفرد بيحدد رمزه بنفسه أول ما يسجّل دخول (set-pin)
    dbRun('INSERT INTO customer_identities (customer_id,name,phone,is_primary) VALUES(?,?,?,1)',[customerId, name, phone]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[customerId,'manual_add',`إضافة يدوية: ${name} - ${phone}`]);
  });
  const c=dbGet('SELECT * FROM customers WHERE personal_qr=?',[pqr]);
  res.json({success:true, customer:c});
});

// ═══ DELETE CUSTOMER ═══
app.delete('/api/customers/:id', PERM.DELETE_CUST, (req,res)=>{
  const c=dbGet('SELECT * FROM customers WHERE id=?',[req.params.id]);
  if(!c) return res.status(404).json({error:'الزبون غير موجود'});
  dbBatch(()=>{
    dbRun('DELETE FROM transactions WHERE customer_id=?',[req.params.id]);
    dbRun('DELETE FROM admin_messages WHERE customer_id=?',[req.params.id]);
    dbRun('DELETE FROM customer_messages WHERE customer_id=?',[req.params.id]);
    dbRun('DELETE FROM login_log WHERE customer_id=?',[req.params.id]);
    dbRun('DELETE FROM customer_identities WHERE customer_id=?',[req.params.id]);
    dbRun('DELETE FROM customers WHERE id=?',[req.params.id]);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)',['delete_customer',`حذف زبون: ${c.name}${c.phone?' - '+c.phone:''}`]);
  });
  push({type:'customer_deleted', customerId:String(req.params.id)});
  res.json({success:true});
});

// REMOVED — link-phone/link-token القديمين استُبدلا بنظام إدارة الأفراد:
// GET/POST/DELETE /api/customers/:id/identities و
// PUT /api/customers/:id/identities/:identityId/reset-pin

app.put('/api/customers/:id/approve', PERM.APPROVE_CUSTS, (req,res)=>{
  dbBatch(()=>{
    dbRun("UPDATE customers SET status='approved' WHERE id=?",[req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'approve','تمت الموافقة']);
  });
  const c=dbGet('SELECT * FROM customers WHERE id=?',[req.params.id]);
  push({type:'customer_status_changed',customerId:String(req.params.id),status:'approved',customer:c});
  res.json({success:true});
});
app.put('/api/customers/:id/reject', PERM.APPROVE_CUSTS, (req,res)=>{
  dbBatch(()=>{
    dbRun("UPDATE customers SET status='rejected' WHERE id=?",[req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'reject','تم الرفض']);
  });
  push({type:'customer_status_changed',customerId:String(req.params.id),status:'rejected'});
  res.json({success:true});
});
app.put('/api/customers/:id/suspend', PERM.APPROVE_CUSTS, (req,res)=>{
  dbBatch(()=>{
    dbRun("UPDATE customers SET status='suspended' WHERE id=?",[req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'suspend','تم التعليق']);
  });
  push({type:'customer_status_changed',customerId:String(req.params.id),status:'suspended'});
  res.json({success:true});
});
app.put('/api/customers/:id/reactivate', PERM.APPROVE_CUSTS, (req,res)=>{
  dbBatch(()=>{
    dbRun("UPDATE customers SET status='approved' WHERE id=?",[req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'reactivate','إعادة تفعيل']);
  });
  push({type:'customer_status_changed',customerId:String(req.params.id),status:'approved'});
  res.json({success:true});
});
// Update bank_name — MUST be before generic PUT /:id to avoid route conflict
app.put('/api/customers/:id/bank-name', PERM.EDIT_CUST, (req, res) => {
  const { bank_name } = req.body;
  const cust = dbGet('SELECT id, name, bank_name FROM customers WHERE id=?', [req.params.id]);
  if (!cust) return res.status(404).json({ error: 'الزبون غير موجود' });
  dbBatch(() => {
    dbRun('UPDATE customers SET bank_name=? WHERE id=?', [bank_name || null, req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [req.params.id, 'update_bank_name',
       bank_name ? `تعيين bank_name: "${bank_name}"` : 'مسح bank_name']);
  });
  res.json({ success: true, bank_name: bank_name || null });
});

app.put('/api/customers/:id', PERM.EDIT_CUST, (req,res)=>{
  const c=dbGet('SELECT * FROM customers WHERE id=?',[req.params.id]);
  if(!c) return res.status(404).json({error:'غير موجود'});
  const {notes,max_debt,category,phone}=req.body;
  // ── تنسيق الاسم إذا أُرسل (customers.name — التعديل من الأدمن)
  let finalName = c.name;
  if(req.body.name !== undefined){
    const nameFmt = formatProperName(req.body.name);
    if(!nameFmt.ok) return res.status(400).json({error: nameFmt.error});
    finalName = nameFmt.value;
  }
  dbBatch(()=>{
    dbRun('UPDATE customers SET notes=?,max_debt=?,category=?,name=?,phone=? WHERE id=?',
      [notes??c.notes,max_debt!==undefined?max_debt:c.max_debt,category??c.category,finalName,phone??c.phone,req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',[req.params.id,'update',`تعديل بيانات — الاسم: ${finalName}`]);
  });
  res.json({success:true});
});

// ═══ TRANSACTIONS ═══
app.get('/api/customers/:id/transactions',(req,res)=>{
  const adminUuid=req.headers['x-device-uuid']||req.query.device_uuid;
  const custUuid=req.headers['x-customer-uuid']||req.query.customer_uuid;
  const isAdmin=adminUuid&&hasPerm(adminUuid,'view_custs');
  const isOwner=!!getOwnerIdentity(custUuid, req.params.id);
  if(!isAdmin&&!isOwner) return res.status(403).json({error:'غير مصرح'});
  res.json(dbAll(`SELECT t.*, c2.name AS cat_name, c2.icon AS cat_icon, ci.name AS identity_name FROM transactions t LEFT JOIN categories c2 ON c2.id=t.cat_id LEFT JOIN customer_identities ci ON ci.id=t.identity_id WHERE t.customer_id=? ORDER BY t.created_at DESC`,[req.params.id]));
});

app.post('/api/transactions',(req,res)=>{
  let {customer_id,type,amount,description,created_by,cat_id,device_uuid}=req.body;
  let identityId=null;
  if(created_by === 'customer'){
    // SECURITY FIX #1: UUID check is now mandatory — no UUID = rejected
    const reqUuid = req.headers['x-customer-uuid'] || req.body?.customer_uuid;
    if(!reqUuid) return res.status(401).json({error:'غير مصرح — معرّف الجهاز مفقود'});
    const ownerIdentity = getOwnerIdentity(reqUuid, customer_id);
    const ownedCust = ownerIdentity && dbGet("SELECT id FROM customers WHERE id=? AND status='approved'",[customer_id]);
    if(!ownedCust) return res.status(403).json({error:'غير مصرح — هذا الحساب لا يخصك'});
    identityId = ownerIdentity.id;
    // SECURITY FIX — الزبون يقدر فقط يسجّل دين على نفسه (طلب شراء/دَين)،
    // ولا يقدر إطلاقًا إنشاء عملية "تسديد" بنفسه (كان هذا يسمح له بتصفير
    // دينه بدون أي دفع فعلي أو موافقة من صاحب المحل). التسديد يسجّله الأدمن فقط.
    if(type !== 'debt') return res.status(403).json({error:'الزبون يقدر يسجل دين على نفسه فقط — التسديد يسجّله صاحب المحل'});
  } else {
    const uuid = req.headers['x-device-uuid'] || device_uuid;
    if(!uuid) return res.status(401).json({error:'معرّف الجهاز مفقود'});
    const neededPerm = type==='debt' ? 'add_debt' : 'add_payment';
    if(!hasPerm(uuid, neededPerm))
      return res.status(403).json({error: type==='debt' ? 'ليس لديك صلاحية إضافة دين' : 'ليس لديك صلاحية إضافة تسديد', perm: neededPerm});
  }
  if(!customer_id||!type||!amount) return res.status(400).json({error:'بيانات ناقصة'});
  if(!['debt','payment'].includes(type)) return res.status(400).json({error:'نوع العملية غير صحيح'});
  const parsedAmount=parseFloat(amount);
  if(isNaN(parsedAmount)||parsedAmount<=0) return res.status(400).json({error:'المبلغ يجب أن يكون أكبر من صفر'});
  const customer=dbGet('SELECT * FROM customers WHERE id=?',[customer_id]);
  if(!customer) return res.status(404).json({error:'الزبون غير موجود'});
  if(type==='debt'&&customer.max_debt>0){
    const curr=dbGet("SELECT COALESCE(SUM(CASE WHEN type='debt' THEN amount ELSE -amount END),0) AS total FROM transactions WHERE customer_id=?",[customer_id]);
    if((curr.total||0)+parsedAmount>customer.max_debt)
      return res.status(400).json({error:`تجاوز الحد الأقصى للدين (${customer.max_debt})`,max_debt:customer.max_debt});
  }
  dbBatch(()=>{
    dbRun('INSERT INTO transactions (customer_id,type,amount,description,created_by,cat_id,identity_id) VALUES(?,?,?,?,?,?,?)',
      [customer_id,type,parsedAmount,description||'',created_by||'admin',cat_id||null,identityId]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [customer_id,type==='debt'?'add_debt':'add_payment',
      `${type==='debt'?'دين':'تسديد'}: ${amount} - ${description||''} (${created_by==='customer'?'الزبون':'المحل'})`]);
  });
  const tx=dbAll('SELECT * FROM transactions WHERE customer_id=? ORDER BY id DESC LIMIT 1',[customer_id])[0];
  if(created_by==='customer') push({type:'customer_added_debt',customer,transaction:tx});
  else push({type:'admin_added_transaction',customerId:String(customer_id),transaction:tx});
  res.json({success:true,transaction:tx});
});

// FIX #2 — DELETE TRANSACTION uses DELETE_TX permission (not ADD_DEBT)
app.delete('/api/transactions/:id', PERM.DELETE_TX, (req,res)=>{
  const tx=dbGet('SELECT * FROM transactions WHERE id=?',[req.params.id]);
  if(!tx) return res.status(404).json({error:'العملية غير موجودة'});
  dbBatch(()=>{
    dbRun('DELETE FROM transactions WHERE id=?',[req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [tx.customer_id,'delete_transaction',
      `حذف عملية: ${tx.type==='debt'?'دين':'تسديد'} ${tx.amount} - ${tx.description||''}`]);
  });
  push({type:'transaction_deleted',customerId:String(tx.customer_id),transactionId:req.params.id});
  res.json({success:true});
});

// ═══ CATEGORIES ═══
app.get('/api/categories',(req,res)=>res.json(dbAll('SELECT * FROM categories ORDER BY id ASC')));
app.post('/api/categories', PERM.MANAGE_SETTINGS, (req,res)=>{
  const {name,icon}=req.body;
  if(!name) return res.status(400).json({error:'الاسم مطلوب'});
  dbRunSave('INSERT INTO categories (name,icon) VALUES(?,?)',[name,icon||'📦']);
  res.json({success:true,category:dbAll('SELECT * FROM categories ORDER BY id DESC LIMIT 1')[0]});
});
app.put('/api/categories/:id', PERM.MANAGE_SETTINGS, (req,res)=>{
  const {name,icon}=req.body;
  if(!name) return res.status(400).json({error:'الاسم مطلوب'});
  dbRunSave('UPDATE categories SET name=?,icon=? WHERE id=?',[name,icon||'📦',req.params.id]);
  res.json({success:true});
});
app.delete('/api/categories/:id', PERM.MANAGE_SETTINGS, (req,res)=>{ dbRunSave('DELETE FROM categories WHERE id=?',[req.params.id]); res.json({success:true}); });

// ═══ ADMIN → CUSTOMER MESSAGES ═══
app.get('/api/messages',(req,res)=>{
  const {customer_id, chat}=req.query;
  // الطلبات القادمة عبر الوسيط (زبائن): يجب إثبات ملكية الحساب، ولا يُسمح بالقائمة الكاملة
  if(req.headers['x-via-relay']){
    if(!customer_id || !getOwnerIdentity(req.headers['x-customer-uuid'], customer_id)) return res.status(403).json({error:'غير مصرح'});
  }
  if(customer_id && chat==='1'){
    return res.json(dbAll("SELECT * FROM admin_messages WHERE kind='chat' AND customer_id=? ORDER BY created_at ASC",[customer_id]));
  }
  if(customer_id){
    // بانرات فوق الصفحة: إشعار عام لكل الزبائن، أو إشعار خاص بهذا الزبون تحديدًا
    return res.json(dbAll("SELECT * FROM admin_messages WHERE kind='global' OR (kind='notice' AND customer_id=?) ORDER BY created_at DESC",[customer_id]));
  }
  res.json(dbAll('SELECT m.*,c.name AS customer_name FROM admin_messages m LEFT JOIN customers c ON c.id=m.customer_id ORDER BY m.created_at DESC'));
});
app.post('/api/messages', PERM.SEND_MSGS, (req,res)=>{
  const {customer_id,message,is_global}=req.body;
  if(!message) return res.status(400).json({error:'الرسالة مطلوبة'});
  // kind: 'global' (بانر لكل الزبائن) | 'notice' (بانر لزبون واحد) | 'chat' (رد محادثة)
  // إن لم يُرسَل صراحة، نستنتجه من is_global للتوافق مع أي طلبات قديمة
  const kind = req.body.kind || (is_global ? 'global' : 'chat');
  dbRunSave('INSERT INTO admin_messages (customer_id,message,is_global,kind) VALUES(?,?,?,?)',[customer_id||null,message,is_global?1:0,kind]);
  const msg=dbAll('SELECT * FROM admin_messages ORDER BY id DESC LIMIT 1')[0];
  push({type:'new_message',message:msg,customer_id:customer_id||null,is_global:is_global?1:0,kind});
  res.json({success:true,message:msg});
});
app.delete('/api/messages/:id', PERM.SEND_MSGS, (req,res)=>{
  dbRunSave('DELETE FROM admin_messages WHERE id=?',[req.params.id]);
  push({type:'message_deleted',message_id:req.params.id});
  res.json({success:true});
});
app.put('/api/messages/:id', PERM.SEND_MSGS, (req,res)=>{
  const {message} = req.body;
  if(!message) return res.status(400).json({error:'الرسالة مطلوبة'});
  const existing = dbGet('SELECT * FROM admin_messages WHERE id=?',[req.params.id]);
  if(!existing) return res.status(404).json({error:'الرسالة غير موجودة'});
  dbRunSave('UPDATE admin_messages SET message=? WHERE id=?',[message, req.params.id]);
  const updated = dbGet('SELECT * FROM admin_messages WHERE id=?',[req.params.id]);
  push({type:'message_updated', message:updated});
  res.json({success:true, message:updated});
});

// ═══ CUSTOMER → ADMIN MESSAGES ═══
app.get('/api/customer-messages',(req,res)=>{
  const unreadOnly=req.query.unread==='1';
  const custId=req.query.customer_id;
  // SECURITY FIX #2: if customer_id provided, caller must be owner OR admin
  if(custId){
    const adminUuid = req.headers['x-device-uuid'] || req.query.device_uuid;
    const custUuid  = req.headers['x-customer-uuid'] || req.query.customer_uuid;
    const isAdmin   = adminUuid && hasPerm(adminUuid,'view_custs');
    const isOwner   = !!getOwnerIdentity(custUuid, custId);
    if(!isAdmin && !isOwner) return res.status(403).json({error:'غير مصرح'});
    return res.json(dbAll(
      `SELECT cm.*,c.name AS customer_name, ci.name AS identity_name FROM customer_messages cm LEFT JOIN customers c ON c.id=cm.customer_id LEFT JOIN customer_identities ci ON ci.id=cm.identity_id WHERE cm.customer_id=? ORDER BY cm.created_at ASC`,
      [custId]
    ));
  }
  // Admin-only for unfiltered access
  const adminUuid = req.headers['x-device-uuid'] || req.query.device_uuid;
  if(!adminUuid || !hasPerm(adminUuid,'view_custs')) return res.status(403).json({error:'غير مصرح'});
  let sql, params=[];
  if(unreadOnly){
    sql=`SELECT cm.*,c.name AS customer_name FROM customer_messages cm LEFT JOIN customers c ON c.id=cm.customer_id WHERE cm.is_read=0 ORDER BY cm.created_at DESC`;
  } else {
    sql=`SELECT cm.*,c.name AS customer_name FROM customer_messages cm LEFT JOIN customers c ON c.id=cm.customer_id ORDER BY cm.created_at DESC LIMIT 100`;
  }
  res.json(dbAll(sql,params));
});

app.get('/api/chat-list', PERM.SEND_MSGS, (req,res)=>{
  const rows=dbAll(`
    SELECT c.id AS customer_id, c.name AS customer_name,
      (SELECT cm2.message FROM customer_messages cm2 WHERE cm2.customer_id=c.id ORDER BY cm2.created_at DESC LIMIT 1) AS last_cust_msg,
      (SELECT am2.message FROM admin_messages am2 WHERE am2.customer_id=c.id AND am2.is_global=0 ORDER BY am2.created_at DESC LIMIT 1) AS last_admin_msg,
      (SELECT MAX(cm3.created_at) FROM customer_messages cm3 WHERE cm3.customer_id=c.id) AS last_cust_time,
      (SELECT MAX(am3.created_at) FROM admin_messages am3 WHERE am3.customer_id=c.id AND am3.is_global=0) AS last_admin_time,
      (SELECT COUNT(*) FROM customer_messages cm4 WHERE cm4.customer_id=c.id AND cm4.is_read=0) AS unread
    FROM customers c
    WHERE c.status='approved'
      AND (EXISTS(SELECT 1 FROM customer_messages WHERE customer_id=c.id)
        OR EXISTS(SELECT 1 FROM admin_messages WHERE customer_id=c.id AND is_global=0))
    ORDER BY COALESCE(last_cust_time, last_admin_time) DESC
  `);
  res.json(rows);
});

app.get('/api/chat/:customer_id', PERM.SEND_MSGS, (req,res)=>{
  const cid=req.params.customer_id;
  const sent=dbAll(`SELECT cm.id,'cust' AS from_side, cm.message, cm.created_at, ci.name AS identity_name FROM customer_messages cm LEFT JOIN customer_identities ci ON ci.id=cm.identity_id WHERE cm.customer_id=?`,[cid]);
  const replies=dbAll(`SELECT id,'admin' AS from_side, message, created_at FROM admin_messages WHERE customer_id=? AND is_global=0`,[cid]);
  const all=[...sent,...replies].sort((a,b)=>String(a.created_at).localeCompare(String(b.created_at)));
  dbRunSave('UPDATE customer_messages SET is_read=1 WHERE customer_id=?',[cid]);
  push({type:'customer_messages_read_by_admin',customer_id:String(cid)});
  res.json(all);
});

app.post('/api/chat/:customer_id/reply', PERM.SEND_MSGS, (req,res)=>{
  const {message}=req.body;
  if(!message) return res.status(400).json({error:'الرسالة مطلوبة'});
  const cid=req.params.customer_id;
  const customer=dbGet('SELECT * FROM customers WHERE id=?',[cid]);
  if(!customer) return res.status(404).json({error:'الزبون غير موجود'});
  dbRunSave('INSERT INTO admin_messages (customer_id,message,is_global,kind) VALUES(?,?,0,?)',[cid,message,'chat']);
  const msg=dbAll('SELECT * FROM admin_messages ORDER BY id DESC LIMIT 1')[0];
  push({type:'new_message',message:msg,customer_id:String(cid),is_global:0,kind:'chat'});
  const shopName = dbGet("SELECT value FROM settings WHERE key='shop_name'")?.value || 'المحل';
  sendPushToCustomer(cid, shopName, message, '/join').catch(()=>{});
  res.json({success:true,message:msg});
});

// SECURITY FIX #3 — POST /api/customer-messages: UUID mandatory
app.post('/api/customer-messages', rlMessage, (req,res)=>{
  const {customer_id,message}=req.body;
  if(!customer_id||!message) return res.status(400).json({error:'بيانات ناقصة'});
  // UUID is now mandatory for customer message sending
  const senderUuid = req.headers['x-customer-uuid'] || req.body?.customer_uuid;
  if(!senderUuid) return res.status(401).json({error:'غير مصرح — معرّف الجهاز مفقود'});
  const ownerIdentity = getOwnerIdentity(senderUuid, customer_id);
  const owned = ownerIdentity && dbGet("SELECT id FROM customers WHERE id=? AND status='approved'",[customer_id]);
  if(!owned) return res.status(403).json({error:'غير مصرح — هذا الحساب لا يخصك'});
  const customer=dbGet('SELECT * FROM customers WHERE id=?',[customer_id]);
  if(!customer) return res.status(404).json({error:'الزبون غير موجود'});
  dbRunSave('INSERT INTO customer_messages (customer_id,message,identity_id) VALUES(?,?,?)',[customer_id,message,ownerIdentity.id]);
  const msg=dbAll('SELECT * FROM customer_messages ORDER BY id DESC LIMIT 1')[0];
  push({type:'customer_message',customerId:String(customer_id),customerName:customer.name,message:msg});
  res.json({success:true,message:msg});
});

app.put('/api/customer-messages/read-all',(req,res)=>{
  dbRunSave('UPDATE customer_messages SET is_read=1');
  push({type:'customer_messages_all_read'});
  res.json({success:true});
});
app.put('/api/customer-messages/:id/read',(req,res)=>{
  dbRunSave('UPDATE customer_messages SET is_read=1 WHERE id=?',[req.params.id]);
  push({type:'customer_message_read',message_id:req.params.id});
  res.json({success:true});
});
app.delete('/api/customer-messages/:id', PERM.SEND_MSGS, (req,res)=>{
  dbRunSave('DELETE FROM customer_messages WHERE id=?',[req.params.id]);
  res.json({success:true});
});

app.post('/api/customer-messages/:id/reply', PERM.SEND_MSGS, (req,res)=>{
  const {reply_text} = req.body;
  if(!reply_text) return res.status(400).json({error:'الرد مطلوب'});
  const cm = dbGet('SELECT * FROM customer_messages WHERE id=?',[req.params.id]);
  if(!cm) return res.status(404).json({error:'الرسالة غير موجودة'});
  dbBatch(()=>{
    dbRun('INSERT INTO admin_messages (customer_id,message,is_global,kind) VALUES(?,?,0,?)',[cm.customer_id, reply_text, 'chat']);
    dbRun('UPDATE customer_messages SET is_read=1 WHERE id=?',[req.params.id]);
  });
  const msg = dbAll('SELECT * FROM admin_messages ORDER BY id DESC LIMIT 1')[0];
  push({type:'new_message', message:msg, customer_id:cm.customer_id, is_global:0, kind:'chat'});
  push({type:'customer_message_read', message_id:req.params.id});
  const shopName2 = dbGet("SELECT value FROM settings WHERE key='shop_name'")?.value || 'المحل';
  sendPushToCustomer(cm.customer_id, shopName2, reply_text, '/join').catch(()=>{});
  res.json({success:true, message:msg});
});

// ═══ PERSONAL QR ═══
app.get('/api/customers/:id/qr',async(req,res)=>{
  const adminUuid = req.headers['x-device-uuid'] || req.query.device_uuid;
  if(!adminUuid || !hasPerm(adminUuid,'view_custs')) return res.status(403).json({error:'غير مصرح'});
  const c=dbGet('SELECT * FROM customers WHERE id=?',[req.params.id]);
  if(!c) return res.status(404).json({error:'غير موجود'});
  const base=getQRBase();
  const url=`${base}/c/${c.personal_qr}`;
  const qr=await QRCode.toDataURL(url,{width:300,margin:2,errorCorrectionLevel:'M',type:'image/png'});
  res.json({qr,url});
});

// ═══ LOGIN LOG ═══
app.get('/api/login-log', PERM.MANAGE_DEVICES, (req,res)=>res.json(dbAll(`
  SELECT l.*,c.name AS customer_name FROM login_log l
  LEFT JOIN customers c ON c.id=l.customer_id
  ORDER BY l.created_at DESC LIMIT 100`)));

app.post('/api/login-log',(req,res)=>{
  const {customer_id,uuid,method,device}=req.body;
  dbRunSave('INSERT INTO login_log (customer_id,uuid,method,device) VALUES(?,?,?,?)',[customer_id,uuid||'',method||'',device||'']);
  res.json({success:true});
});

// ═══ STATS ═══
app.get('/api/stats', PERM.VIEW_DASH, (req,res)=>{
  const totalDebt=dbGet("SELECT COALESCE(SUM(CASE WHEN type='debt' THEN amount ELSE -amount END),0) AS total FROM transactions");
  const customersCount=dbGet("SELECT COUNT(*) AS count FROM customers WHERE status='approved'");
  const pendingCount=dbGet("SELECT COUNT(*) AS count FROM customers WHERE status='pending'");
  const topDebtor=dbGet(`SELECT c.name, COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt
    FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.status='approved' GROUP BY c.id ORDER BY total_debt DESC LIMIT 1`);
  const monthlyData=dbAll(`SELECT strftime('%Y-%m',created_at) AS month,
    SUM(CASE WHEN type='debt' THEN amount ELSE 0 END) AS debts,
    SUM(CASE WHEN type='payment' THEN amount ELSE 0 END) AS payments
    FROM transactions GROUP BY month ORDER BY month DESC LIMIT 6`);
  const todayStats=dbGet(`SELECT COALESCE(SUM(CASE WHEN type='debt' THEN amount ELSE 0 END),0) AS debts,
    COALESCE(SUM(CASE WHEN type='payment' THEN amount ELSE 0 END),0) AS payments, COUNT(*) AS count
    FROM transactions WHERE date(created_at)=date('now','localtime')`);
  const days=parseInt(dbGet("SELECT value FROM settings WHERE key='old_debt_days'")?.value||30);
  const oldDebtsCount=dbGet(`SELECT COUNT(*) AS count FROM (
    SELECT c.id FROM customers c JOIN transactions t ON t.customer_id=c.id WHERE c.status='approved'
    GROUP BY c.id HAVING SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END)>0
    AND CAST(julianday('now','localtime')-julianday(MIN(t.created_at)) AS INTEGER)>?)`,[days]);
  const unreadMsgs=dbGet("SELECT COUNT(*) AS count FROM customer_messages WHERE is_read=0");
  res.json({totalDebt:totalDebt?.total||0,customersCount:customersCount?.count||0,
    pendingCount:pendingCount?.count||0,topDebtor,monthlyData,todayStats,
    oldDebtsCount:oldDebtsCount?.count||0,unreadMsgs:unreadMsgs?.count||0});
});

// ═══ EXPORT/IMPORT ═══
app.get('/api/export/excel', PERM.VIEW_REPORTS, (req,res)=>{
  const s={}; dbAll('SELECT key,value FROM settings').forEach(r=>s[r.key]=r.value);
  const custs=dbAll(`SELECT c.id,c.name,c.phone,c.category,c.notes,c.max_debt,
    COALESCE(SUM(CASE WHEN t.type='debt' THEN t.amount ELSE -t.amount END),0) AS total_debt,c.created_at
    FROM customers c LEFT JOIN transactions t ON t.customer_id=c.id WHERE c.status='approved' GROUP BY c.id`);
  const txs=dbAll(`SELECT t.*,c.name AS customer_name,cat.name AS cat_name
    FROM transactions t JOIN customers c ON c.id=t.customer_id LEFT JOIN categories cat ON cat.id=t.cat_id
    ORDER BY t.created_at DESC`);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(custs.map(c=>({'الاسم':c.name,'الجوال':c.phone||'','التصنيف':c.category==='vip'?'مميز':'عادي',[`الدين (${s.currency})`]:c.total_debt,'الحد الأقصى':c.max_debt||'غير محدد','ملاحظات':c.notes||'','تاريخ التسجيل':c.created_at}))),'الزبائن');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(txs.map(t=>({'الزبون':t.customer_name,'النوع':t.type==='debt'?'دين':'تسديد',[`المبلغ (${s.currency})`]:t.amount,'الصنف':t.cat_name||'','الوصف':t.description||'','بواسطة':t.created_by==='admin'?'المحل':'الزبون','التاريخ':t.created_at}))),'العمليات');
  const buf=XLSX.write(wb,{type:'buffer',bookType:'xlsx'});
  res.setHeader('Content-Disposition','attachment; filename=debt_report.xlsx');
  res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

app.get('/api/export/excel/:id', PERM.VIEW_REPORTS, (req,res)=>{
  const s={}; dbAll('SELECT key,value FROM settings').forEach(r=>s[r.key]=r.value);
  const c=dbGet('SELECT * FROM customers WHERE id=?',[req.params.id]);
  if(!c) return res.status(404).json({error:'غير موجود'});
  const txs=dbAll('SELECT t.*,cat.name AS cat_name FROM transactions t LEFT JOIN categories cat ON cat.id=t.cat_id WHERE t.customer_id=? ORDER BY t.created_at DESC',[req.params.id]);
  const total=txs.reduce((a,t)=>t.type==='debt'?a+t.amount:a-t.amount,0);
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet([{'الاسم':c.name,'الجوال':c.phone||'',[`الدين (${s.currency})`]:total}]),'الملخص');
  XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(txs.map(t=>({'النوع':t.type==='debt'?'دين':'تسديد',[`المبلغ (${s.currency})`]:t.amount,'الصنف':t.cat_name||'','الوصف':t.description||'','بواسطة':t.created_by==='admin'?'المحل':'الزبون','التاريخ':t.created_at}))),'العمليات');
  const buf=XLSX.write(wb,{type:'buffer',bookType:'xlsx'});
  res.setHeader('Content-Disposition',`attachment; filename=customer_${c.id}.xlsx`);
  res.setHeader('Content-Type','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

app.get('/api/export/json', PERM.VIEW_REPORTS, (req,res)=>{
  const s={}; dbAll('SELECT key,value FROM settings').forEach(r=>{ if(r.key!=='admin_password') s[r.key]=r.value; });
  const data={
    exported_at:new Date().toISOString(),
    version:3,
    settings:s,
    customers:dbAll('SELECT * FROM customers'),
    transactions:dbAll('SELECT * FROM transactions'),
    categories:dbAll('SELECT * FROM categories'),
    admin_messages:dbAll('SELECT * FROM admin_messages'),
    customer_messages:dbAll('SELECT * FROM customer_messages'),
  };
  res.setHeader('Content-Disposition','attachment; filename=backup_'+Date.now()+'.json');
  res.setHeader('Content-Type','application/json');
  res.json(data);
});

app.post('/api/import/json', PERM.MANAGE_SETTINGS, (req,res)=>{
  try{
    const data=req.body;
    if(!data.customers||!data.transactions) return res.status(400).json({error:'ملف غير صحيح'});
    let custCount=0, txCount=0;
    dbBatch(()=>{
      if(data.settings && typeof data.settings === 'object'){
        Object.entries(data.settings).forEach(([k,v])=>{
          if(k!=='admin_password') try{ dbRun('INSERT OR REPLACE INTO settings (key,value) VALUES(?,?)',[k,v]); }catch(e){}
        });
      }
      if(data.categories) data.categories.forEach(c=>{
        try{ dbRun('INSERT OR IGNORE INTO categories (id,name,icon,created_at) VALUES(?,?,?,?)',[c.id,c.name,c.icon||'📦',c.created_at]); }catch(e){}
      });
      data.customers.forEach(c=>{
        try{
          dbRun('INSERT OR IGNORE INTO customers (id,uuid,phone,name,status,category,max_debt,notes,personal_qr,created_at) VALUES(?,?,?,?,?,?,?,?,?,?)',
            [c.id,c.uuid||null,c.phone||null,c.name,c.status||'pending',c.category||'regular',c.max_debt||0,c.notes||'',c.personal_qr||randToken(),c.created_at]);
          custCount++;
        }catch(e){}
      });
      data.transactions.forEach(t=>{
        try{
          dbRun('INSERT OR IGNORE INTO transactions (id,customer_id,type,amount,description,cat_id,created_by,created_at) VALUES(?,?,?,?,?,?,?,?)',
            [t.id,t.customer_id,t.type,t.amount,t.description||'',t.cat_id||null,t.created_by||'admin',t.created_at]);
          txCount++;
        }catch(e){}
      });
      if(data.admin_messages) data.admin_messages.forEach(m=>{
        try{ dbRun('INSERT OR IGNORE INTO admin_messages (id,customer_id,message,is_global,created_at) VALUES(?,?,?,?,?)',[m.id,m.customer_id||null,m.message,m.is_global||0,m.created_at]); }catch(e){}
      });
      if(data.customer_messages) data.customer_messages.forEach(m=>{
        try{ dbRun('INSERT OR IGNORE INTO customer_messages (id,customer_id,message,is_read,created_at) VALUES(?,?,?,?,?)',[m.id,m.customer_id,m.message,m.is_read||0,m.created_at]); }catch(e){}
      });
      dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)',['import',`استيراد: ${custCount} زبون، ${txCount} عملية`]);
    });
    push({type:'data_imported'});
    res.json({success:true,customers:custCount,transactions:txCount});
  }catch(e){
    res.status(500).json({error:'خطأ في الاستيراد: '+e.message});
  }
});

// ═══ QR ═══
app.get('/api/qr',async(req,res)=>{
  const base=getQRBase();
  const url=`${base}/join`;
  const qr=await QRCode.toDataURL(url,{width:300,margin:2,errorCorrectionLevel:'M',type:'image/png'});
  res.json({qr,url});
});

// ═══ AUDIT ═══
app.get('/api/audit', PERM.MANAGE_DEVICES, (req,res)=>res.json(dbAll(`
  SELECT a.*,c.name AS customer_name FROM audit_log a
  LEFT JOIN customers c ON c.id=a.customer_id ORDER BY a.created_at DESC LIMIT 200`)));

// ═══════════════════════════════════════════════════════════
// ═══ ADMIN ROLES & PERMISSIONS ══════════════════════════════
// ═══════════════════════════════════════════════════════════

const ROLE_DEFAULTS = {
  master: { view_dash:1, view_custs:1, add_debt:1, add_payment:1, edit_cust:1, delete_cust:1, approve_custs:1, view_bank:1, edit_bank:1, manage_devices:1, manage_settings:1, view_reports:1, send_msgs:1, delete_tx:1 },
  admin:  { view_dash:1, view_custs:1, add_debt:1, add_payment:1, edit_cust:1, delete_cust:0, approve_custs:1, view_bank:1, edit_bank:1, manage_devices:0, manage_settings:0, view_reports:1, send_msgs:1, delete_tx:1 },
  cashier:{ view_dash:1, view_custs:1, add_debt:1, add_payment:1, edit_cust:0, delete_cust:0, approve_custs:0, view_bank:0, edit_bank:0, manage_devices:0, manage_settings:0, view_reports:0, send_msgs:0, delete_tx:0 },
  viewer: { view_dash:1, view_custs:1, add_debt:0, add_payment:0, edit_cust:0, delete_cust:0, approve_custs:0, view_bank:1, edit_bank:0, manage_devices:0, manage_settings:0, view_reports:1, send_msgs:0, delete_tx:0 },
};
const ROLE_LABELS = { master:'رئيسي 👑', admin:'مدير', cashier:'كاشير', viewer:'مشاهد' };

function getDevicePerms(uuid) {
  const dev = dbGet('SELECT * FROM admin_devices WHERE uuid=?', [uuid]);
  if (!dev || dev.status !== 'approved') return null;
  if (dev.is_master) return { ...ROLE_DEFAULTS.master, role: 'master', is_master: 1, device_name: dev.device_name, custom_label: dev.custom_label || '' };
  const role = dev.role || 'admin';
  const base = { ...(ROLE_DEFAULTS[role] || ROLE_DEFAULTS.admin) };
  try { const custom = JSON.parse(dev.perms || '{}'); Object.assign(base, custom); } catch(e) {}
  return { ...base, role, is_master: 0, device_name: dev.device_name, custom_label: dev.custom_label || '' };
}

app.get('/api/admin/perms/:uuid', (req, res) => {
  const perms = getDevicePerms(req.params.uuid);
  if (!perms) return res.status(403).json({ error: 'جهاز غير مصرح' });
  res.json(perms);
});

app.get('/api/admin/devices', PERM.MANAGE_DEVICES, (req, res) => {
  const devs = dbAll('SELECT * FROM admin_devices ORDER BY is_master DESC, created_at ASC');
  res.json(devs.map(d => {
    const { password_hash, ...rest } = d;
    return {
      ...rest,
      role: d.role || (d.is_master ? 'master' : 'admin'),
      perms_resolved: getDevicePerms(d.uuid) || {},
      has_own_password: !!password_hash,
    };
  }));
});

app.put('/api/admin/devices/:uuid/role', requireMaster, (req, res) => {
  const { role, custom_label, perms } = req.body;
  const dev = dbGet('SELECT * FROM admin_devices WHERE uuid=?', [req.params.uuid]);
  if (!dev) return res.status(404).json({ error: 'الجهاز غير موجود' });
  if (dev.is_master) return res.status(400).json({ error: 'لا يمكن تعديل صلاحيات الجهاز الرئيسي' });
  dbBatch(()=>{
    dbRun('UPDATE admin_devices SET role=?, custom_label=?, perms=? WHERE uuid=?',
      [role || dev.role || 'admin', custom_label ?? dev.custom_label ?? '', JSON.stringify(perms || {}), req.params.uuid]);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)', ['update_role', `تحديث دور ${dev.device_name}: ${role}`]);
  });
  push({ type: 'device_role_updated', uuid: req.params.uuid, role });
  res.json({ success: true });
});

// إضافة مدير مباشرة من اللوحة — اسم + دور/صلاحيات + كلمة سر خاصة فيه، بدون
// المرور بخطوة "كلمة السر المشتركة + انتظار موافقة". يُنشأ فوراً بحالة معتمدة،
// وبيرتبط تلقائياً بأول جهاز يسجّل دخول بكلمة سره.
app.post('/api/admin/devices/direct', requireMaster, (req, res) => {
  const { label, role, perms, password } = req.body || {};
  const cleanLabel = String(label || '').trim().slice(0, 60);
  if (!cleanLabel) return res.status(400).json({ error: 'اسم المدير مطلوب' });
  if (!password || String(password).length < 4) return res.status(400).json({ error: 'كلمة السر 4 أحرف على الأقل' });
  const uuid = 'mgr_' + crypto.randomBytes(8).toString('hex');
  dbBatch(() => {
    dbRun('INSERT INTO admin_devices (uuid,device_name,status,is_master,role,custom_label,perms,password_hash) VALUES(?,?,?,?,?,?,?,?)',
      [uuid, cleanLabel, 'approved', 0, role || 'admin', cleanLabel, JSON.stringify(perms || {}), scryptHash(String(password))]);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)', ['add_manager', `إضافة مدير مباشر: ${cleanLabel}`]);
  });
  res.json({ success: true, uuid });
});

// تعيين/تغيير كلمة سر خاصة بمدير موجود (يفعّل تسجيل الدخول المباشر لجهاز جديد
// بدون كلمة السر المشتركة، حتى لو الحساب أُنشئ أصلاً بالطريقة القديمة)
app.put('/api/admin/devices/:uuid/password', requireMaster, (req, res) => {
  const dev = dbGet('SELECT * FROM admin_devices WHERE uuid=?', [req.params.uuid]);
  if (!dev) return res.status(404).json({ error: 'الجهاز غير موجود' });
  if (dev.is_master) return res.status(400).json({ error: 'لا يمكن تعديل الجهاز الرئيسي من هون' });
  const { password } = req.body || {};
  if (!password || String(password).length < 4) return res.status(400).json({ error: 'كلمة السر 4 أحرف على الأقل' });
  dbBatch(() => {
    dbRun('UPDATE admin_devices SET password_hash=? WHERE uuid=?', [scryptHash(String(password)), req.params.uuid]);
    dbRun('INSERT INTO audit_log (action,details) VALUES(?,?)', ['set_manager_password', `تعيين كلمة سر خاصة: ${dev.custom_label||dev.device_name}`]);
  });
  res.json({ success: true });
});

// ═══════════════════════════════════════════════════════════
// ═══ BANK ═══════════════════════════════════════════════════
// ═══════════════════════════════════════════════════════════

app.get('/api/bank/stats', PERM.VIEW_BANK, (req, res) => {
  const tx    = dbGet("SELECT COUNT(*) AS n, COALESCE(SUM(recv),0) AS recv, COALESCE(SUM(paid),0) AS paid FROM bank_tx");
  const man   = dbGet("SELECT COUNT(*) AS n, COALESCE(SUM(recv),0) AS recv, COALESCE(SUM(paid),0) AS paid FROM bank_manual");
  const files = dbGet("SELECT COUNT(*) AS n FROM bank_files");
  const iss   = dbGet("SELECT COUNT(*) AS n FROM bank_issues");
  const names = dbAll("SELECT DISTINCT name FROM bank_tx UNION SELECT DISTINCT name FROM bank_manual");
  res.json({
    tx_count   : (tx?.n||0) + (man?.n||0),
    total_recv : (tx?.recv||0) + (man?.recv||0),
    total_paid : (tx?.paid||0) + (man?.paid||0),
    files_count: files?.n||0,
    names_count: names.length,
    issues_count: iss?.n||0
  });
});

// ═══ BANK ACCOUNTS — حسابات متعددة لكل مصدر ═══
const BANK_VALID_SRC = ['palislam','quds','jawwal','mohammad'];

app.get('/api/bank/accounts', PERM.VIEW_BANK, (req, res) => {
  const { src } = req.query;
  let sql = "SELECT * FROM bank_accounts WHERE 1=1";
  const params = [];
  if (src && src !== 'all') { sql += " AND src=?"; params.push(src); }
  sql += " ORDER BY is_default DESC, created_at ASC";
  res.json(dbAll(sql, params));
});

app.post('/api/bank/accounts', PERM.EDIT_BANK, (req, res) => {
  const { src, label, owner_names } = req.body || {};
  if (!src || !BANK_VALID_SRC.includes(src)) return res.status(400).json({ error: 'مصدر بنكي غير صالح' });
  if (!label || typeof label !== 'string' || !label.trim()) return res.status(400).json({ error: 'اسم الحساب مطلوب' });
  const id = 'acc_' + crypto.randomBytes(6).toString('hex');
  dbRunSave('INSERT INTO bank_accounts (id,src,label,owner_names) VALUES(?,?,?,?)',
    [id, src, label.trim().slice(0,80), String(owner_names||'').trim().slice(0,500)]);
  res.json({ success: true, id });
});

app.patch('/api/bank/accounts/:id', PERM.EDIT_BANK, (req, res) => {
  const acc = dbGet("SELECT * FROM bank_accounts WHERE id=?", [req.params.id]);
  if (!acc) return res.status(404).json({ error: 'الحساب غير موجود' });
  const { label, owner_names } = req.body || {};
  if (label !== undefined && (!label || !String(label).trim())) return res.status(400).json({ error: 'اسم الحساب لا يمكن أن يكون فارغاً' });
  const newLabel = label !== undefined ? String(label).trim().slice(0,80) : acc.label;
  const newOwners = owner_names !== undefined ? String(owner_names).trim().slice(0,500) : acc.owner_names;
  dbRunSave('UPDATE bank_accounts SET label=?, owner_names=? WHERE id=?', [newLabel, newOwners, req.params.id]);
  res.json({ success: true });
});

app.delete('/api/bank/accounts/:id', PERM.EDIT_BANK, (req, res) => {
  const acc = dbGet("SELECT * FROM bank_accounts WHERE id=?", [req.params.id]);
  if (!acc) return res.status(404).json({ error: 'الحساب غير موجود' });
  // أي حساب قابل للحذف — حتى الافتراضي. لو انحذف آخر حساب لمصدر معيّن،
  // resolveBankAccountId بينشئ حساب افتراضي جديد تلقائياً أول ما يُحتاج (استيراد جديد).
  let txDeleted = 0, filesDeleted = 0;
  dbBatch(() => {
    txDeleted = dbGet("SELECT COUNT(*) AS n FROM bank_tx WHERE account_id=?", [req.params.id])?.n || 0;
    filesDeleted = dbGet("SELECT COUNT(*) AS n FROM bank_files WHERE account_id=?", [req.params.id])?.n || 0;
    dbRun('DELETE FROM bank_issues WHERE file_id IN (SELECT id FROM bank_files WHERE account_id=?)', [req.params.id]);
    dbRun('DELETE FROM bank_tx WHERE account_id=?', [req.params.id]);
    dbRun('DELETE FROM bank_files WHERE account_id=?', [req.params.id]);
    dbRun('DELETE FROM bank_accounts WHERE id=?', [req.params.id]);
  });
  res.json({ success: true, tx_deleted: txDeleted, files_deleted: filesDeleted });
});

// ═══ التجّار والفئات ═══
app.get('/api/bank/merchant-categories', PERM.VIEW_BANK, (req, res) => {
  res.json(dbAll("SELECT * FROM bank_merchant_categories ORDER BY name"));
});
app.post('/api/bank/merchant-categories', PERM.EDIT_BANK, (req, res) => {
  const name = String(req.body?.name || '').trim().slice(0, 60);
  if (!name) return res.status(400).json({ error: 'اسم الفئة مطلوب' });
  try {
    dbRunSave('INSERT INTO bank_merchant_categories (name) VALUES (?)', [name]);
    res.json({ success: true, name });
  } catch(e) { res.status(400).json({ error: 'الفئة موجودة مسبقاً' }); }
});
app.patch('/api/bank/merchant-categories/:id', PERM.EDIT_BANK, (req, res) => {
  const cat = dbGet("SELECT * FROM bank_merchant_categories WHERE id=?", [req.params.id]);
  if (!cat) return res.status(404).json({ error: 'الفئة غير موجودة' });
  const name = String(req.body?.name || '').trim().slice(0, 60);
  if (!name) return res.status(400).json({ error: 'اسم الفئة مطلوب' });
  dbBatch(() => {
    dbRun('UPDATE bank_merchant_categories SET name=? WHERE id=?', [name, req.params.id]);
    dbRun('UPDATE bank_merchants SET category=? WHERE category=?', [name, cat.name]);
  });
  res.json({ success: true });
});
app.delete('/api/bank/merchant-categories/:id', PERM.EDIT_BANK, (req, res) => {
  const cat = dbGet("SELECT * FROM bank_merchant_categories WHERE id=?", [req.params.id]);
  if (!cat) return res.status(404).json({ error: 'الفئة غير موجودة' });
  const remaining = dbAll("SELECT name FROM bank_merchant_categories WHERE id!=? ORDER BY name LIMIT 1", [req.params.id]);
  const fallback = remaining[0]?.name || null;
  dbBatch(() => {
    dbRun('UPDATE bank_merchants SET category=? WHERE category=?', [fallback, cat.name]);
    dbRun('DELETE FROM bank_merchant_categories WHERE id=?', [req.params.id]);
  });
  res.json({ success: true, reassigned_to: fallback });
});

app.get('/api/bank/merchants', PERM.VIEW_BANK, (req, res) => {
  res.json(dbAll("SELECT * FROM bank_merchants ORDER BY name"));
});
app.post('/api/bank/merchants', PERM.EDIT_BANK, (req, res) => {
  const name = String(req.body?.name || '').trim();
  if (!name) return res.status(400).json({ error: 'الاسم مطلوب' });
  const category = req.body?.category ? String(req.body.category).trim().slice(0,60) : null;
  const note = String(req.body?.note || '').trim().slice(0, 300);
  dbRunSave('INSERT OR REPLACE INTO bank_merchants (name,category,note) VALUES (?,?,?)', [name, category, note]);
  res.json({ success: true });
});
app.patch('/api/bank/merchants/:name', PERM.EDIT_BANK, (req, res) => {
  const m = dbGet("SELECT * FROM bank_merchants WHERE name=?", [req.params.name]);
  if (!m) return res.status(404).json({ error: 'غير مصنّف كتاجر' });
  const category = req.body?.category !== undefined ? (req.body.category ? String(req.body.category).trim().slice(0,60) : null) : m.category;
  const note = req.body?.note !== undefined ? String(req.body.note).trim().slice(0,300) : m.note;
  dbRunSave('UPDATE bank_merchants SET category=?, note=? WHERE name=?', [category, note, req.params.name]);
  res.json({ success: true });
});
app.delete('/api/bank/merchants/:name', PERM.EDIT_BANK, (req, res) => {
  dbRunSave('DELETE FROM bank_merchants WHERE name=?', [req.params.name]);
  res.json({ success: true });
});

app.get('/api/bank/files', PERM.VIEW_BANK, (req, res) => {
  res.json(dbAll("SELECT * FROM bank_files ORDER BY added_at DESC"));
});

// يرجع account_id صالح لهذا الـsrc: يستخدم المُرسَل إذا كان يعود فعلاً لنفس src،
// وإلا يقع على أي حساب موجود لذلك المصدر، وإلا (لو انحذفوا كلهم) ينشئ
// حساباً افتراضياً جديداً تلقائياً بصمت — عشان الاستيراد ما ينكسر أبداً.
function resolveBankAccountId(src, accountId) {
  if (accountId) {
    const acc = dbGet("SELECT id FROM bank_accounts WHERE id=? AND src=?", [accountId, src]);
    if (acc) return acc.id;
  }
  const existing = dbGet("SELECT id FROM bank_accounts WHERE src=? ORDER BY is_default DESC, created_at ASC LIMIT 1", [src]);
  if (existing) return existing.id;
  if (!BANK_SRC_LABELS[src]) return null; // src غير معروف أصلاً — ما في شي نعيد إنشاءه
  const newId = 'acc_' + src + '_' + crypto.randomBytes(4).toString('hex');
  dbRun("INSERT INTO bank_accounts (id,src,label,is_default) VALUES(?,?,?,1)", [newId, src, BANK_SRC_LABELS[src]]);
  return newId;
}

app.post('/api/bank/files', PERM.EDIT_BANK, (req, res) => {
  const { id, name, src, tx_count, total_recv, total_paid, account_id } = req.body;
  if (!id || !name || !src) return res.status(400).json({ error: 'بيانات ناقصة' });
  const accId = resolveBankAccountId(src, account_id);
  dbRunSave('INSERT OR REPLACE INTO bank_files (id,name,src,tx_count,total_recv,total_paid,account_id) VALUES(?,?,?,?,?,?,?)',
    [id, name, src, tx_count||0, total_recv||0, total_paid||0, accId]);
  res.json({ success: true });
});

app.delete('/api/bank/files/:id', PERM.EDIT_BANK, (req, res) => {
  const id = req.params.id;
  dbBatch(()=>{
    dbRun('DELETE FROM bank_tx WHERE file_id=?', [id]);
    dbRun('DELETE FROM bank_issues WHERE file_id=?', [id]);
    dbRun('DELETE FROM bank_files WHERE id=?', [id]);
  });
  res.json({ success: true });
});

app.get('/api/bank/tx', PERM.VIEW_BANK, (req, res) => {
  const { src, file_id, q, type, date_from, date_to, min_amt, max_amt, page, per_page, account_id } = req.query;
  let sql = "SELECT * FROM bank_tx WHERE 1=1";
  const params = [];
  if (src && src !== 'all')  { sql += " AND src=?";        params.push(src); }
  if (account_id && account_id !== 'all') { sql += " AND account_id=?"; params.push(account_id); }
  if (file_id && file_id !== 'all') { sql += " AND file_id=?"; params.push(file_id); }
  if (type === 'recv')       { sql += " AND recv IS NOT NULL AND recv > 0"; }
  if (type === 'paid')       { sql += " AND paid IS NOT NULL AND paid > 0"; }
  if (date_from)             { sql += " AND tx_date >= ?";  params.push(date_from); }
  if (date_to)               { sql += " AND tx_date <= ?";  params.push(date_to); }
  if (min_amt)               { sql += " AND (COALESCE(recv,0)+COALESCE(paid,0)) >= ?"; params.push(parseFloat(min_amt)); }
  if (max_amt)               { sql += " AND (COALESCE(recv,0)+COALESCE(paid,0)) <= ?"; params.push(parseFloat(max_amt)); }
  if (q)                     { sql += " AND (name LIKE ? OR raw LIKE ? OR file_name LIKE ?)"; const qp='%'+q+'%'; params.push(qp,qp,qp); }
  const total = db.prepare(sql.replace('SELECT *','SELECT COUNT(*) AS n')).getAsObject(params)?.n || 0;
  const pg = parseInt(page)||1, pp = parseInt(per_page)||100;
  sql += " ORDER BY sort_ms DESC, tx_date DESC LIMIT ? OFFSET ?";
  params.push(pp, (pg-1)*pp);
  const rows = dbAll(sql, params);
  res.json({ total, page: pg, per_page: pp, rows });
});

app.post('/api/bank/tx/bulk', PERM.EDIT_BANK, (req, res) => {
  const { txs } = req.body;
  if (!Array.isArray(txs) || !txs.length) return res.status(400).json({ error: 'لا توجد حركات' });
  let inserted = 0;
  dbBatch(()=>{
    for (const t of txs) {
      try {
        const accId = resolveBankAccountId(t.src||'', t.accountId||t.account_id);
        const nd = normDT(t);
        dbRun(
          'INSERT OR IGNORE INTO bank_tx (id,file_id,file_name,src,name,raw,recv,paid,tx_date,tx_time,sort_ms,inferred,account_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
          [t.id, t.fileId||'', t.fileName||'', t.src||'', t.name||'', t.raw||'',
           t.recv!=null?t.recv:null, t.paid!=null?t.paid:null,
           nd.date, nd.time, nd.sortMs, t.inferred?1:0, accId]
        );
        inserted++;
      } catch(e) {}
    }
  });
  res.json({ success: true, inserted });
});

// توحيد تواريخ الحركات المحفوظة (يُستدعى من الإعدادات ← فحص التواريخ)
app.put('/api/bank/tx-dates', PERM.EDIT_BANK, (req, res) => {
  const { fixes } = req.body;
  if (!Array.isArray(fixes) || !fixes.length) return res.status(400).json({ error: 'لا توجد تعديلات' });
  let updated = 0;
  dbBatch(()=>{
    for (const f of fixes) {
      if (!f || !f.id || !/^\d{4}-\d{2}-\d{2}$/.test(String(f.date||''))) continue;
      const tm = /^\d{2}:\d{2}:\d{2}$/.test(String(f.time||'')) ? f.time : '';
      const sm = Number(f.sortMs)||0;
      dbRun('UPDATE bank_tx SET tx_date=?, tx_time=?, sort_ms=? WHERE id=?', [f.date, tm, sm, f.id]);
      dbRun('UPDATE bank_manual SET tx_date=?, tx_time=?, sort_ms=? WHERE id=?', [f.date, tm, sm, f.id]);
      updated++;
    }
  });
  res.json({ success: true, updated });
});

// تصحيح تاريخ/وصف المعاملات الناتجة عن تسويات بنكية سابقة: تاريخها = تاريخ الحركة البنكية الأصلية
function settledDateRows() {
  const rows = [];
  for (const table of ['bank_tx', 'bank_manual']) {
    dbAll(`SELECT id,name,tx_date,tx_time,settled_tx_id FROM ${table} WHERE settled=1 AND settled_tx_id IS NOT NULL AND settled_tx_id>0`).forEach(e => {
      const t = dbGet("SELECT id,created_at,description FROM transactions WHERE id=? AND created_by='bank'", [e.settled_tx_id]);
      if (!t) return;
      const nd = normDT({ date: e.tx_date, time: e.tx_time });
      if (!/^\d{4}-\d{2}-\d{2}$/.test(nd.date)) return;
      const want = nd.date + ' ' + (nd.time || '00:00:00');
      const d0 = t.description || '';
      const desc = (d0.startsWith('تسوية بنكية') && / — \d{4}-\d{2}-\d{2}$/.test(d0)) ? d0.replace(/\d{4}-\d{2}-\d{2}$/, fmtDMY(nd.date)) : d0;
      if (t.created_at !== want || desc !== d0) rows.push({ txId: t.id, created_at: want, description: desc, was: t.created_at });
    });
  }
  return rows;
}
app.get('/api/bank/settled-dates', PERM.VIEW_BANK, (req, res) => {
  const r = settledDateRows();
  res.json({ count: r.length, sample: r.slice(0, 5) });
});
app.put('/api/bank/settled-dates', PERM.EDIT_BANK, (req, res) => {
  const r = settledDateRows();
  dbBatch(() => { r.forEach(x => dbRun('UPDATE transactions SET created_at=?, description=? WHERE id=?', [x.created_at, x.description, x.txId])); });
  res.json({ success: true, updated: r.length });
});


app.delete('/api/bank/tx/:id', PERM.EDIT_BANK, (req, res) => {
  dbRunSave('DELETE FROM bank_tx WHERE id=?', [req.params.id]);
  res.json({ success: true });
});

app.delete('/api/bank/tx', PERM.EDIT_BANK, (req, res) => {
  dbBatch(()=>{
    dbRun('DELETE FROM bank_tx');
    dbRun('DELETE FROM bank_files');
    dbRun('DELETE FROM bank_issues');
  });
  res.json({ success: true });
});

app.get('/api/bank/issues', (req, res) => {
  res.json(dbAll("SELECT * FROM bank_issues ORDER BY created_at DESC"));
});

app.post('/api/bank/issues/bulk', PERM.EDIT_BANK, (req, res) => {
  const { issues } = req.body;
  if (!Array.isArray(issues)) return res.status(400).json({ error: 'بيانات غير صحيحة' });
  dbBatch(()=>{
    for (const i of issues) {
      try {
        dbRun('INSERT OR IGNORE INTO bank_issues (id,src,file_id,file_name,row_label,reason,raw) VALUES(?,?,?,?,?,?,?)',
          [i.id||i.createdAt+Math.random(), i.src||'', i.fileId||i.file_id||'',
           i.fileName||i.file_name||'', i.rowLabel||i.row_label||'', i.reason||'', i.raw||'']);
      } catch(e) {}
    }
  });
  res.json({ success: true });
});

app.delete('/api/bank/issues', PERM.EDIT_BANK, (req, res) => {
  dbRunSave('DELETE FROM bank_issues');
  res.json({ success: true });
});

// FIX #9 — bank_aliases: PRIMARY KEY is (original_name, src) to support per-source aliases
app.get('/api/bank/aliases', (req, res) => {
  const rows = dbAll("SELECT * FROM bank_aliases");
  const map = {};
  rows.forEach(r => {
    if(!map[r.original_name]) map[r.original_name]={};
    map[r.original_name][r.src||''] = r.alias;
  });
  res.json(map);
});

app.post('/api/bank/aliases', PERM.EDIT_BANK, (req, res) => {
  // Accepts { aliases: { "original": { "src": "alias" } } } or legacy { "original": "alias" }
  // Also accepts { deleteAll: true } to clear all aliases
  const { aliases, deleteAll } = req.body;
  if (deleteAll === true) {
    dbRunSave('DELETE FROM bank_aliases');
    return res.json({ success: true, deleted: true });
  }
  if (!aliases || typeof aliases !== 'object') return res.status(400).json({ error: 'بيانات غير صحيحة' });
  dbBatch(()=>{
    for (const [orig, val] of Object.entries(aliases)) {
      if (typeof val === 'string') {
        // Legacy format: apply to all sources
        if (!val.trim()) dbRun('DELETE FROM bank_aliases WHERE original_name=?', [orig]);
        else dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [orig,'',val.trim()]);
      } else if (typeof val === 'object') {
        for (const [src, alias] of Object.entries(val)) {
          if (!alias || !alias.trim()) dbRun('DELETE FROM bank_aliases WHERE original_name=? AND src=?', [orig,src]);
          else dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [orig,src,alias.trim()]);
        }
      }
    }
  });
  res.json({ success: true });
});

app.get('/api/bank/manual', (req, res) => {
  res.json(dbAll("SELECT * FROM bank_manual ORDER BY sort_ms DESC, tx_date DESC"));
});

app.post('/api/bank/manual', PERM.EDIT_BANK, (req, res) => {
  const { id, name, recv, paid, tx_date, tx_time, note, sort_ms } = req.body;
  if (!id || !name) return res.status(400).json({ error: 'الاسم مطلوب' });
  const nd = normDT({ date: tx_date, time: tx_time, sortMs: sort_ms });
  dbRunSave('INSERT OR REPLACE INTO bank_manual (id,name,recv,paid,tx_date,tx_time,note,sort_ms) VALUES(?,?,?,?,?,?,?,?)',
    [id, name, recv||null, paid||null, nd.date, nd.time, note||'', nd.sortMs]);
  res.json({ success: true });
});

app.delete('/api/bank/manual/:id', PERM.EDIT_BANK, (req, res) => {
  dbRunSave('DELETE FROM bank_manual WHERE id=?', [req.params.id]);
  res.json({ success: true });
});

app.delete('/api/bank/manual', PERM.EDIT_BANK, (req, res) => {
  dbRunSave('DELETE FROM bank_manual');
  res.json({ success: true });
});

// يبني شرط IN آمن (parameterized) من قائمة account_ids بالـquery، أو null لو ما في فلترة
function bankAccountScope(req) {
  const raw = req.query.account_ids;
  if (!raw) return null;
  const ids = String(raw).split(',').map(s=>s.trim()).filter(Boolean);
  if (!ids.length) return null;
  return { ph: ids.map(()=>'?').join(','), ids };
}

app.get('/api/bank/export/json', PERM.VIEW_BANK, (req, res) => {
  const scope = bankAccountScope(req);
  const data = {
    exported_at: new Date().toISOString(),
    tx: scope ? dbAll(`SELECT * FROM bank_tx WHERE account_id IN (${scope.ph})`, scope.ids) : dbAll("SELECT * FROM bank_tx"),
    files: scope ? dbAll(`SELECT * FROM bank_files WHERE account_id IN (${scope.ph})`, scope.ids) : dbAll("SELECT * FROM bank_files"),
    issues: scope ? dbAll(`SELECT * FROM bank_issues WHERE file_id IN (SELECT id FROM bank_files WHERE account_id IN (${scope.ph}))`, scope.ids) : dbAll("SELECT * FROM bank_issues"),
    aliases: dbAll("SELECT * FROM bank_aliases"),
    manual: dbAll("SELECT * FROM bank_manual")
  };
  res.setHeader('Content-Disposition', 'attachment; filename=bank_session_' + Date.now() + '.json');
  res.setHeader('Content-Type', 'application/json');
  res.json(data);
});

app.get('/api/bank/export/excel', PERM.VIEW_BANK, (req, res) => {
  const scope = bankAccountScope(req);
  const aliasRows = dbAll("SELECT * FROM bank_aliases");
  const aliasMap = {};
  aliasRows.forEach(r => {
    if(!aliasMap[r.original_name]) aliasMap[r.original_name]={};
    aliasMap[r.original_name][r.src||''] = r.alias;
  });
  const dn = (name, src) => (aliasMap[name]?.[src] || aliasMap[name]?.[''] || name);
  const txRows = (scope ? dbAll(`SELECT * FROM bank_tx WHERE account_id IN (${scope.ph}) ORDER BY sort_ms DESC`, scope.ids) : dbAll("SELECT * FROM bank_tx ORDER BY sort_ms DESC")).map(t => ({
    'الاسم': dn(t.name, t.src), 'الاسم الأصلي': t.name,
    'المصدر': t.src, 'وارد (₪)': t.recv||'', 'صادر (₪)': t.paid||'',
    'التاريخ': t.tx_date, 'الوقت': t.tx_time,
    'الملف': t.file_name, 'حالة الوقت': t.inferred?'تقديري':'محدد', 'النص الأصلي': t.raw
  }));
  const manRows = dbAll("SELECT * FROM bank_manual ORDER BY sort_ms DESC").map(m => ({
    'الاسم': m.name, 'الاسم الأصلي': m.name,
    'المصدر': 'يدوي', 'وارد (₪)': m.recv||'', 'صادر (₪)': m.paid||'',
    'التاريخ': m.tx_date, 'الوقت': m.tx_time,
    'الملف': '—', 'حالة الوقت': 'محدد', 'النص الأصلي': m.note||''
  }));
  const filesRows = scope ? dbAll(`SELECT * FROM bank_files WHERE account_id IN (${scope.ph})`, scope.ids) : dbAll("SELECT * FROM bank_files");
  const issuesRows = scope ? dbAll(`SELECT * FROM bank_issues WHERE file_id IN (SELECT id FROM bank_files WHERE account_id IN (${scope.ph}))`, scope.ids) : dbAll("SELECT * FROM bank_issues");
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([...txRows, ...manRows]), 'الحركات البنكية');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(filesRows), 'الملفات');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(issuesRows), 'المراجعة');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', 'attachment; filename=bank_export_' + Date.now() + '.xlsx');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// GET /api/bank/export/reviews — تصدير سجل المراجعة (مستقل عن الحركات)
app.get('/api/bank/export/reviews', PERM.VIEW_BANK, (req, res) => {
  const issues = dbAll("SELECT src, file_name, row_label, reason, raw, created_at FROM bank_issues ORDER BY created_at DESC");
  const wb = XLSX.utils.book_new();
  const rows = issues.map(i => ({
    'المصدر': i.src||'—', 'الملف': i.file_name||'—', 'الصف': i.row_label||'—',
    'السبب': i.reason||'—', 'النص الأصلي': i.raw||'—', 'التاريخ': i.created_at||'—'
  }));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.length ? rows : [{'ملاحظة':'لا توجد مراجعات'}]), 'سجل المراجعة');
  const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
  res.setHeader('Content-Disposition', 'attachment; filename=bank_reviews_' + Date.now() + '.xlsx');
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.send(buf);
});

// POST /api/bank/import/batch — استيراد دفعة واحدة ذرياً (ملف + حركات + مراجعات في transaction واحدة)
app.post('/api/bank/import/batch', PERM.EDIT_BANK, (req, res) => {
  try {
    const { file, txs, issues } = req.body;
    if (!file || !file.id || !Array.isArray(txs)) return res.status(400).json({ error: 'بيانات الدفعة ناقصة' });
    let inserted = 0;
    dbBatch(() => {
      const accId = resolveBankAccountId(file.src||'', file.account_id||file.accountId);
      dbRun('INSERT OR REPLACE INTO bank_files (id,name,src,tx_count,total_recv,total_paid,account_id) VALUES(?,?,?,?,?,?,?)',
        [file.id, file.name, file.src, file.tx_count||0, file.total_recv||0, file.total_paid||0, accId]);
      for (const t of txs) {
        try {
          const nd = normDT(t);
          dbRun('INSERT OR IGNORE INTO bank_tx (id,file_id,file_name,src,name,raw,recv,paid,tx_date,tx_time,sort_ms,inferred,account_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
            [t.id, t.fileId||t.file_id||'', t.fileName||t.file_name||'', t.src||'', t.name||'', t.raw||'',
             t.recv!=null?t.recv:null, t.paid!=null?t.paid:null,
             nd.date, nd.time, nd.sortMs, t.inferred?1:0, accId]);
          inserted++;
        } catch(e) {}
      }
      if (Array.isArray(issues)) {
        for (const i of issues) {
          try { dbRun('INSERT OR IGNORE INTO bank_issues (id,src,file_id,file_name,row_label,reason,raw) VALUES(?,?,?,?,?,?,?)',
            [i.id, i.src||'', i.fileId||i.file_id||'', i.fileName||i.file_name||'', i.rowLabel||i.row_label||'', i.reason||'', i.raw||'']); } catch(e) {}
        }
      }
    });
    res.json({ success: true, inserted, file_id: file.id });
  } catch(e) {
    res.status(500).json({ error: 'خطأ في استيراد الدفعة: ' + e.message });
  }
});

app.post('/api/bank/import/json', PERM.EDIT_BANK, (req, res) => {
  try {
    const data = req.body;
    let txCount = 0, fileCount = 0;
    dbBatch(()=>{
      if (Array.isArray(data.files)) {
        data.files.forEach(f => {
          try {
            const accId = resolveBankAccountId(f.src||'', f.account_id||f.accountId);
            dbRun('INSERT OR IGNORE INTO bank_files (id,name,src,tx_count,total_recv,total_paid,added_at,account_id) VALUES(?,?,?,?,?,?,?,?)',
              [f.id, f.name, f.src, f.tx_count||f.count||0, f.total_recv||f.totalRecv||0, f.total_paid||f.totalPaid||0, f.added_at||f.addedAt||null, accId]);
            fileCount++;
          } catch(e) {}
        });
      }
      if (Array.isArray(data.tx)) {
        data.tx.forEach(t => {
          try {
            const accId = resolveBankAccountId(t.src||'', t.account_id||t.accountId);
            const nd = normDT(t);
            dbRun('INSERT OR IGNORE INTO bank_tx (id,file_id,file_name,src,name,raw,recv,paid,tx_date,tx_time,sort_ms,inferred,account_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
              [t.id, t.fileId||t.file_id||'', t.fileName||t.file_name||'', t.src||'', t.name||'', t.raw||'',
               t.recv!=null?t.recv:null, t.paid!=null?t.paid:null, nd.date, nd.time, nd.sortMs, t.inferred?1:0, accId]);
            txCount++;
          } catch(e) {}
        });
      }
      if (Array.isArray(data.issues)) {
        data.issues.forEach(i => {
          try { dbRun('INSERT OR IGNORE INTO bank_issues (id,src,file_id,file_name,row_label,reason,raw) VALUES(?,?,?,?,?,?,?)',
            [i.id, i.src||i.source||'', i.fileId||i.file_id||'', i.fileName||i.file_name||'', i.rowLabel||i.row_label||'', i.reason||'', i.raw||'']); } catch(e) {}
        });
      }
      if (data.aliases) {
        const al = typeof data.aliases === 'string' ? JSON.parse(data.aliases) : data.aliases;
        if (Array.isArray(al)) {
          al.forEach(r => { try { dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [r.original_name, r.src||'', r.alias]); } catch(e) {} });
        } else {
          Object.entries(al).forEach(([k,v]) => {
            if(typeof v === 'string') { try { dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [k,'',v]); } catch(e) {} }
          });
        }
      }
      if (Array.isArray(data.manual)) {
        data.manual.forEach(m => {
          try { const nd = normDT(m); dbRun('INSERT OR IGNORE INTO bank_manual (id,name,recv,paid,tx_date,tx_time,note,sort_ms) VALUES(?,?,?,?,?,?,?,?)',
            [m.id, m.name||'', m.recv||null, m.paid||null, nd.date, nd.time, m.note||'', nd.sortMs]); } catch(e) {}
        });
      }
    });
    res.json({ success: true, files: fileCount, tx: txCount });
  } catch(e) {
    res.status(500).json({ error: 'خطأ في الاستيراد: ' + e.message });
  }
});

// ═══ استيراد متقدم (v2) — استراتيجيات دمج + حل تعارضات + فلترة ═══
// body: { tx, files, issues, aliases, manual, options:{strategy, conflict, what, date_from, date_to, account_ids, confirm_replace_all} }
app.post('/api/bank/import/json/advanced', PERM.EDIT_BANK, (req, res) => {
  try {
    const data = req.body || {};
    const opts = data.options || {};
    const strategy = ['smart','new_only','overwrite','replace_all'].includes(opts.strategy) ? opts.strategy : 'smart';
    const conflict = ['keep_new','keep_existing','keep_both'].includes(opts.conflict) ? opts.conflict : 'keep_new';
    const what = ['all','tx_only','no_aliases'].includes(opts.what) ? opts.what : 'all';
    const dateFrom = opts.date_from || null, dateTo = opts.date_to || null;
    const accScope = Array.isArray(opts.account_ids) && opts.account_ids.length ? new Set(opts.account_ids) : null;

    let inserted=0, updated=0, skipped=0, remapped=0, filesCount=0;

    dbBatch(() => {
      if (strategy === 'replace_all') {
        if (!opts.confirm_replace_all) throw new Error('يلزم تأكيد صريح (confirm_replace_all) لحذف البيانات قبل الاستيراد');
        if (accScope) {
          const ph = [...accScope].map(()=>'?').join(',');
          dbRun(`DELETE FROM bank_issues WHERE file_id IN (SELECT id FROM bank_files WHERE account_id IN (${ph}))`, [...accScope]);
          dbRun(`DELETE FROM bank_tx WHERE account_id IN (${ph})`, [...accScope]);
          dbRun(`DELETE FROM bank_files WHERE account_id IN (${ph})`, [...accScope]);
        } else {
          dbRun('DELETE FROM bank_tx'); dbRun('DELETE FROM bank_files'); dbRun('DELETE FROM bank_issues');
        }
      }

      if (Array.isArray(data.files)) {
        data.files.forEach(f => {
          const accId = resolveBankAccountId(f.src||'', f.account_id||f.accountId);
          if (accScope && !accScope.has(accId)) return;
          try {
            dbRun('INSERT OR IGNORE INTO bank_files (id,name,src,tx_count,total_recv,total_paid,added_at,account_id) VALUES(?,?,?,?,?,?,?,?)',
              [f.id, f.name, f.src, f.tx_count||f.count||0, f.total_recv||f.totalRecv||0, f.total_paid||f.totalPaid||0, f.added_at||f.addedAt||null, accId]);
            filesCount++;
          } catch(e) {}
        });
      }

      if (Array.isArray(data.tx)) {
        data.tx.forEach(t => {
          const accId = resolveBankAccountId(t.src||'', t.account_id||t.accountId);
          if (accScope && !accScope.has(accId)) { skipped++; return; }
          const nd = normDT(t);
          const d = nd.date;
          if (dateFrom && d && d < dateFrom) { skipped++; return; }
          if (dateTo && d && d > dateTo) { skipped++; return; }
          const vals = [t.id, t.fileId||t.file_id||'', t.fileName||t.file_name||'', t.src||'', t.name||'', t.raw||'',
            t.recv!=null?t.recv:null, t.paid!=null?t.paid:null, d, nd.time, nd.sortMs, t.inferred?1:0, accId];
          const existing = t.id ? dbGet('SELECT id FROM bank_tx WHERE id=?', [t.id]) : null;
          if (!existing) {
            try {
              dbRun('INSERT INTO bank_tx (id,file_id,file_name,src,name,raw,recv,paid,tx_date,tx_time,sort_ms,inferred,account_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)', vals);
              inserted++;
            } catch(e) { skipped++; }
            return;
          }
          // الحركة موجودة مسبقاً — القرار حسب الاستراتيجية/التعارض
          if (strategy === 'new_only') { skipped++; return; }
          if (strategy === 'overwrite' || conflict === 'keep_new') {
            try {
              dbRun('UPDATE bank_tx SET file_id=?,file_name=?,src=?,name=?,raw=?,recv=?,paid=?,tx_date=?,tx_time=?,sort_ms=?,inferred=?,account_id=? WHERE id=?',
                [...vals.slice(1), t.id]);
              updated++;
            } catch(e) { skipped++; }
            return;
          }
          if (conflict === 'keep_existing') { skipped++; return; }
          if (conflict === 'keep_both') {
            const newId = t.id + '_dup' + Date.now().toString(36) + Math.random().toString(36).slice(2,6);
            try {
              dbRun('INSERT INTO bank_tx (id,file_id,file_name,src,name,raw,recv,paid,tx_date,tx_time,sort_ms,inferred,account_id) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',
                [newId, ...vals.slice(1)]);
              remapped++;
            } catch(e) { skipped++; }
            return;
          }
          skipped++;
        });
      }

      if (what !== 'tx_only' && Array.isArray(data.issues)) {
        data.issues.forEach(i => {
          try { dbRun('INSERT OR IGNORE INTO bank_issues (id,src,file_id,file_name,row_label,reason,raw) VALUES(?,?,?,?,?,?,?)',
            [i.id, i.src||i.source||'', i.fileId||i.file_id||'', i.fileName||i.file_name||'', i.rowLabel||i.row_label||'', i.reason||'', i.raw||'']); } catch(e) {}
        });
      }
      if (what === 'all' && data.aliases) {
        const al = typeof data.aliases === 'string' ? JSON.parse(data.aliases) : data.aliases;
        if (Array.isArray(al)) {
          al.forEach(r => { try { dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [r.original_name, r.src||'', r.alias]); } catch(e) {} });
        } else {
          Object.entries(al).forEach(([k,v]) => {
            if (typeof v === 'string') { try { dbRun('INSERT OR REPLACE INTO bank_aliases (original_name,src,alias) VALUES(?,?,?)', [k,'',v]); } catch(e) {} }
          });
        }
      }
      if (what === 'all' && Array.isArray(data.manual)) {
        data.manual.forEach(m => {
          try { const nd = normDT(m); dbRun('INSERT OR IGNORE INTO bank_manual (id,name,recv,paid,tx_date,tx_time,note,sort_ms) VALUES(?,?,?,?,?,?,?,?)',
            [m.id, m.name||'', m.recv||null, m.paid||null, nd.date, nd.time, m.note||'', nd.sortMs]); } catch(e) {}
        });
      }
    });

    res.json({ success: true, inserted, updated, skipped, remapped, files: filesCount });
  } catch(e) {
    res.status(500).json({ error: 'خطأ في الاستيراد المتقدم: ' + e.message });
  }
});

// ═══════════════════════════════════════════════════════════
// ═══ BANK PERSISTENT — تصدير/استيراد السجل الدائم ═══════════
// (bank_identity + bank_aliases + bank_manual)
// هذه البيانات لا تُحذف بـ "حذف الكل" لكن يجب نسخها احتياطياً
// ═══════════════════════════════════════════════════════════

// GET /api/bank/export/persistent — تصدير السجل الدائم كاملاً
app.get('/api/bank/export/persistent', PERM.VIEW_BANK, (req, res) => {
  const data = {
    exported_at : new Date().toISOString(),
    version     : 1,
    type        : 'bank_persistent',
    identity    : dbAll("SELECT * FROM bank_identity"),
    aliases     : dbAll("SELECT * FROM bank_aliases"),
    manual      : dbAll("SELECT * FROM bank_manual")
  };
  res.setHeader('Content-Disposition', 'attachment; filename=bank_persistent_' + Date.now() + '.json');
  res.setHeader('Content-Type', 'application/json');
  res.json(data);
});

// POST /api/bank/import/persistent — استيراد السجل الدائم (دمج بدون حذف)
app.post('/api/bank/import/persistent', PERM.EDIT_BANK, (req, res) => {
  try {
    const data = req.body;
    let idCount = 0, aliasCount = 0, manCount = 0;
    dbBatch(() => {
      // bank_identity: ON CONFLICT(customer_id, bank_name) → تحديث src/alias إن كانت فارغة
      if (Array.isArray(data.identity)) {
        data.identity.forEach(r => {
          try {
            dbRun(`
              INSERT INTO bank_identity (customer_id, bank_name, src, alias)
              VALUES (?, ?, ?, ?)
              ON CONFLICT(customer_id, bank_name) DO UPDATE SET
                src        = CASE WHEN excluded.src  != '' THEN excluded.src  ELSE src  END,
                alias      = CASE WHEN excluded.alias != '' THEN excluded.alias ELSE alias END,
                updated_at = datetime('now','localtime')
            `, [r.customer_id, (r.bank_name||'').trim(), (r.src||'').trim(), (r.alias||'').trim()]);
            idCount++;
          } catch(e) {}
        });
      }
      // bank_aliases: PRIMARY KEY (original_name, src) → INSERT OR REPLACE
      if (Array.isArray(data.aliases)) {
        data.aliases.forEach(r => {
          try {
            dbRun('INSERT OR REPLACE INTO bank_aliases (original_name, src, alias) VALUES (?, ?, ?)',
              [r.original_name, r.src || '', r.alias]);
            aliasCount++;
          } catch(e) {}
        });
      }
      // bank_manual: PRIMARY KEY id → INSERT OR IGNORE (لا نعيد كتابة موجودة)
      if (Array.isArray(data.manual)) {
        data.manual.forEach(m => {
          try {
            dbRun(`INSERT OR IGNORE INTO bank_manual
                     (id, name, recv, paid, tx_date, tx_time, note, sort_ms, customer_id, match_conf)
                   VALUES (?,?,?,?,?,?,?,?,?,?)`,
              [m.id, m.name || '', m.recv ?? null, m.paid ?? null,
               m.tx_date || m.date || '', m.tx_time || m.time || '',
               m.note || '', m.sort_ms || m.sortMs || 0,
               m.customer_id ?? null, m.match_conf || null]);
            manCount++;
          } catch(e) {}
        });
      }
    });
    saveDB();
    res.json({ success: true, identity: idCount, aliases: aliasCount, manual: manCount });
  } catch(e) {
    res.status(500).json({ error: 'خطأ في استيراد السجل الدائم: ' + e.message });
  }
});

// ═══════════════════════════════════════════════════════════
// ═══ BANK ↔ CUSTOMER LINKING (المقترحات البنكية) ═══════════
// ═══════════════════════════════════════════════════════════

// Migration: add customer_id + match columns to bank_tx and bank_manual
function runBankLinkMigrations() {
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN customer_id  INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN match_conf   TEXT DEFAULT NULL"); } catch(e){}  // 'auto' | 'manual' | null
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN settled      INTEGER DEFAULT 0"); } catch(e){}
  try { db.run("ALTER TABLE bank_tx     ADD COLUMN settled_tx_id INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN customer_id  INTEGER DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN match_conf   TEXT DEFAULT NULL"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN settled      INTEGER DEFAULT 0"); } catch(e){}
  try { db.run("ALTER TABLE bank_manual ADD COLUMN settled_tx_id INTEGER DEFAULT NULL"); } catch(e){}
  db.run("CREATE INDEX IF NOT EXISTS idx_banktx_cust   ON bank_tx(customer_id)");
  db.run("CREATE INDEX IF NOT EXISTS idx_bankman_cust  ON bank_manual(customer_id)");
  saveDB();
}

// ═══════════════════════════════════════════════════════════
// ═══ NAME NORMALIZATION ENGINE ══════════════════════════════
// ═══════════════════════════════════════════════════════════

// Normalize a name for fuzzy comparison:
// - strip diacritics & special chars
// - unify Arabic hamza/alef variants
// - lowercase Latin
// - collapse whitespace
// ═══════════════════════════════════════════════════════════════════
// NAME FORMATTING & VALIDATION
// ═══════════════════════════════════════════════════════════════════
//
// مسارات الأسماء في النظام:
//   1. customers.name      → الاسم الذي يُدخله الزبون عند التسجيل
//                            يُعرض في كل أنحاء النظام (واجهة الأدمن والزبون)
//   2. customers.bank_name → الاسم الحرفي في كشفات البنك
//                            يُستخدم كمرجع أول للمطابقة التلقائية
//   3. bank_aliases.alias  → اسم مستعار يُعيَّن لكل اسم بنكي خام
//                            يُساعد في مطابقة أسماء مكتوبة بأشكال مختلفة
//   4. bank_tx.name        → الاسم الخام كما ورد في ملف البنك
//   5. bank_manual.name    → الاسم في الحركات البنكية المُدخلة يدوياً
//
// أولوية المطابقة:  bank_name (1) → alias exact (2) → fuzzy alias (3) → fuzzy raw (4)
// ═══════════════════════════════════════════════════════════════════

/**
 * formatProperName — يُنسّق اسم الزبون بشكل احترافي
 *
 * يُطبَّق على:  customers.name  عند التسجيل / الإضافة اليدوية / التعديل
 *
 * ما يفعله:
 *   - يُزيل المسافات الزائدة بين الكلمات وفي الأطراف
 *   - يُحوّل أول حرف من كل كلمة إلى حرف كبير (للأسماء اللاتينية)
 *   - يحافظ على الأحرف العربية كما هي
 *   - يحذف أي أحرف خاصة غير مرغوبة (يُبقي على الفاصلة والنقطة والشرطة)
 *   - يرفض الأسماء الأقصر من حرفين أو الأطول من 60 حرفاً
 *
 * @param {string} raw  - الاسم كما أدخله المستخدم
 * @returns {{ ok: boolean, value: string, error?: string }}
 */
function formatProperName(raw) {
  if (!raw || typeof raw !== 'string') return { ok: false, value: '', error: 'الاسم مطلوب' };

  // 1. حذف أحرف خاصة غير مسموح بها (يُبقي حروف عربية ولاتينية وأرقام ومسافة وشرطة ونقطة)
  let v = raw
    .replace(/[^\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF a-zA-Z0-9.\-']/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!v) return { ok: false, value: '', error: 'الاسم لا يحتوي على أحرف صالحة' };
  if (v.length < 2)  return { ok: false, value: v, error: 'الاسم قصير جداً (حرفان على الأقل)' };
  if (v.length > 60) return { ok: false, value: v, error: 'الاسم طويل جداً (60 حرفاً كحد أقصى)' };

  // 2. تكبير أول حرف من كل كلمة (للأحرف اللاتينية فقط — العربية لا تتأثر)
  v = v.replace(/\b([a-z])/g, ch => ch.toUpperCase());

  return { ok: true, value: v };
}

function normalizeName(s) {
  if (!s) return '';
  return s
    .replace(/[\u064B-\u065F\u0670]/g, '')   // strip Arabic diacritics (tashkeel)
    .replace(/[\u0622\u0623\u0625\u0671]/g, '\u0627')  // unify alef variants → ا
    .replace(/\u0629/g, '\u0647')             // taa marbuta → ha
    .replace(/\u064A/g, '\u064A')             // ensure ya
    .replace(/[^\u0600-\u06FF\uFB50-\uFDFF\uFE70-\uFEFF a-z0-9]/gi, ' ')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

// Word-token Jaccard similarity on normalized names
function nameSimilarity(a, b) {
  const na = normalizeName(a), nb = normalizeName(b);
  if (!na || !nb) return 0;
  const wa = new Set(na.split(' ').filter(w => w.length > 1));
  const wb = new Set(nb.split(' ').filter(w => w.length > 1));
  if (!wa.size || !wb.size) return 0;
  let common = 0;
  wa.forEach(w => { if (wb.has(w)) common++; });
  return common / Math.max(wa.size, wb.size);
}

// Resolve display name for a bank entry:
// Priority: alias (per-src) > alias (global) > raw name
function applyAlias(name, src) {
  if (!name) return '';
  const row = dbGet(
    "SELECT alias FROM bank_aliases WHERE original_name=? AND (src=? OR src='') ORDER BY CASE WHEN src=? THEN 0 ELSE 1 END LIMIT 1",
    [name, src || '', src || '']
  );
  return row ? row.alias : name;
}

// Auto-match all unlinked bank entries to customers
// Priority order:
//   1. Exact match on customer.bank_name           (100% — hardwired from previous manual link)
//   2. Exact match on alias → customer.name        (100% — alias resolves perfectly)
//   3. Fuzzy match: normalized alias vs customer.name (≥ 0.6 Jaccard)
//   4. Fuzzy match: normalized raw name vs customer.name (≥ 0.75 — stricter, no alias help)
function runAutoMatch() {
  const customers = dbAll("SELECT id, name, bank_name FROM customers WHERE status='approved'");
  if (!customers.length) return { matched: 0, by_bank_name: 0, by_alias: 0, by_fuzzy: 0, by_identity: 0 };

  // ── السجل الدائم: بناء فهرس سريع { bank_name_normalized → customer_id } ──
  const identityRows = dbAll("SELECT customer_id, bank_name FROM bank_identity");
  const identityMap  = new Map(); // normName → customer_id
  for (const r of identityRows) {
    identityMap.set(normalizeName(r.bank_name), r.customer_id);
  }

  let matched = 0, byBankName = 0, byAlias = 0, byFuzzy = 0, byIdentity = 0;

  function matchEntry(rawName, src) {
    if (!rawName) return null;
    const normRaw  = normalizeName(rawName);
    const aliased  = applyAlias(rawName, src);
    const normAlias = normalizeName(aliased);

    // 0. السجل الدائم — أعلى أولوية (ربط مسبق مؤكد متعدد الحسابات)
    const idCustId = identityMap.get(normRaw);
    if (idCustId) {
      const cust = customers.find(c => c.id === idCustId);
      if (cust) return { cust, conf: 'identity', score: 1.0 };
    }

    // 1. Exact bank_name match (case-insensitive normalized)
    for (const c of customers) {
      if (c.bank_name && normalizeName(c.bank_name) === normRaw) {
        return { cust: c, conf: 'bank_name', score: 1.0 };
      }
    }

    // 2. Alias resolves to exact customer name
    if (aliased !== rawName) {
      for (const c of customers) {
        if (normalizeName(c.name) === normAlias) {
          return { cust: c, conf: 'alias_exact', score: 1.0 };
        }
      }
    }

    // 3. Fuzzy: aliased name vs customer name (threshold 0.6)
    let best = null, bestScore = 0;
    for (const c of customers) {
      const score = nameSimilarity(aliased, c.name);
      if (score > bestScore) { bestScore = score; best = c; }
    }
    if (best && bestScore >= 0.6) {
      return { cust: best, conf: 'fuzzy_alias', score: bestScore };
    }

    // 4. Fuzzy: raw name vs customer name (stricter 0.75 — no alias benefit)
    if (aliased === rawName) {
      for (const c of customers) {
        const score = nameSimilarity(rawName, c.name);
        if (score > bestScore) { bestScore = score; best = c; }
      }
      if (best && bestScore >= 0.75) {
        return { cust: best, conf: 'fuzzy_raw', score: bestScore };
      }
    }

    return null;
  }

  // Process bank_tx
  const unlinkedTx = dbAll("SELECT id, name, src FROM bank_tx WHERE customer_id IS NULL");
  for (const tx of unlinkedTx) {
    const m = matchEntry(tx.name, tx.src);
    if (m) {
      dbRun("UPDATE bank_tx SET customer_id=?, match_conf=? WHERE id=?", [m.cust.id, m.conf, tx.id]);
      // ← تسجيل في السجل الدائم تلقائياً عند كل مطابقة ناجحة
      upsertBankIdentity(m.cust.id, tx.name, tx.src || '');
      matched++;
      if (m.conf === 'identity')           byIdentity++;
      else if (m.conf === 'bank_name')     byBankName++;
      else if (m.conf.startsWith('alias')) byAlias++;
      else                                  byFuzzy++;
    }
  }

  // Process bank_manual
  const unlinkedMan = dbAll("SELECT id, name FROM bank_manual WHERE customer_id IS NULL");
  for (const m2 of unlinkedMan) {
    const m = matchEntry(m2.name, '');
    if (m) {
      dbRun("UPDATE bank_manual SET customer_id=?, match_conf=? WHERE id=?", [m.cust.id, m.conf, m2.id]);
      upsertBankIdentity(m.cust.id, m2.name, '');
      matched++;
      if (m.conf === 'identity')           byIdentity++;
      else if (m.conf === 'bank_name')     byBankName++;
      else if (m.conf.startsWith('alias')) byAlias++;
      else                                  byFuzzy++;
    }
  }

  if (matched > 0) saveDB();
  return { matched, by_bank_name: byBankName, by_alias: byAlias, by_fuzzy: byFuzzy, by_identity: byIdentity };
}

// مقترح 2 — Auto-match endpoint
app.post('/api/bank/auto-match', PERM.EDIT_BANK, (req, res) => {
  const result = runAutoMatch();
  res.json({ success: true, ...result });
});

// مقترح 3 — Manual link: link a bank tx to a customer
// Also saves bank_name on the customer if not already set (or if save_bank_name=true)
app.put('/api/bank/tx/:id/link', PERM.EDIT_BANK, (req, res) => {
  const { customer_id, save_bank_name } = req.body;
  if (!customer_id) return res.status(400).json({ error: 'customer_id مطلوب' });

  const entry = dbGet('SELECT * FROM bank_tx WHERE id=?', [req.params.id])
             || dbGet('SELECT * FROM bank_manual WHERE id=?', [req.params.id]);
  if (!entry) return res.status(404).json({ error: 'الحركة غير موجودة' });

  const table = dbGet('SELECT id FROM bank_tx WHERE id=?', [req.params.id]) ? 'bank_tx' : 'bank_manual';

  // Check if customer already has a bank_name
  const cust = dbGet('SELECT id, name, bank_name FROM customers WHERE id=?', [customer_id]);
  if (!cust) return res.status(404).json({ error: 'الزبون غير موجود' });

  const shouldSaveBankName = save_bank_name || !cust.bank_name;

  dbBatch(() => {
    dbRun(`UPDATE ${table} SET customer_id=?, match_conf='manual' WHERE id=?`, [customer_id, req.params.id]);
    // Save bank_name on customer if not set or explicitly requested
    if (shouldSaveBankName && entry.name) {
      dbRun('UPDATE customers SET bank_name=? WHERE id=?', [entry.name, customer_id]);
    }
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [customer_id, 'bank_link',
       `ربط يدوي: ${entry.name} ${entry.recv||entry.paid} ₪` +
       (shouldSaveBankName ? ` — حُفظ bank_name: "${entry.name}"` : '')]);
  });
  // ← السجل الدائم: حفظ الاسم البنكي تلقائياً
  if (entry.name) upsertBankIdentity(customer_id, entry.name, entry.src || '');

  return res.json({
    success: true,
    table,
    bank_name_saved: shouldSaveBankName,
    bank_name: shouldSaveBankName ? entry.name : cust.bank_name
  });
});

// Unlink a bank tx from customer
app.put('/api/bank/tx/:id/unlink', PERM.EDIT_BANK, (req, res) => {
  dbRun("UPDATE bank_tx SET customer_id=NULL, match_conf=NULL WHERE id=?", [req.params.id]);
  dbRun("UPDATE bank_manual SET customer_id=NULL, match_conf=NULL WHERE id=?", [req.params.id]);
  saveDB();
  res.json({ success: true });
});

// مقترح 4 — Auto-settle: create a payment transaction from a linked bank tx
app.post('/api/bank/tx/:id/settle', PERM.EDIT_BANK, (req, res) => {
  // Works for both bank_tx and bank_manual
  let entry = dbGet('SELECT * FROM bank_tx WHERE id=?', [req.params.id]);
  let table = 'bank_tx';
  if (!entry) { entry = dbGet('SELECT * FROM bank_manual WHERE id=?', [req.params.id]); table = 'bank_manual'; }
  if (!entry) return res.status(404).json({ error: 'الحركة غير موجودة' });
  if (!entry.customer_id) return res.status(400).json({ error: 'يجب ربط الحركة بزبون أولاً' });
  if (entry.settled) return res.status(400).json({ error: 'تم تسوية هذه الحركة مسبقاً' });

  const amount = entry.recv || entry.paid;
  if (!amount || amount <= 0) return res.status(400).json({ error: 'مبلغ غير صالح' });

  const type = entry.recv ? 'payment' : 'debt'; // وارد = تسديد، صادر = دين
  const nd = normDT({ date: entry.tx_date, time: entry.tx_time });
  const desc = `تسوية بنكية — ${entry.name}${nd.date ? ' — ' + fmtDMY(nd.date) : ''}`;
  // تاريخ المعاملة = تاريخ ووقت الحركة البنكية الأصلية (لا لحظة التسوية)
  const bankTs = /^\d{4}-\d{2}-\d{2}$/.test(nd.date) ? nd.date + ' ' + (nd.time || '00:00:00') : null;

  dbBatch(() => {
    if (bankTs) dbRun('INSERT INTO transactions (customer_id,type,amount,description,created_by,created_at) VALUES(?,?,?,?,?,?)',
      [entry.customer_id, type, amount, desc, 'bank', bankTs]);
    else dbRun('INSERT INTO transactions (customer_id,type,amount,description,created_by) VALUES(?,?,?,?,?)',
      [entry.customer_id, type, amount, desc, 'bank']);
    const newTx = dbAll('SELECT * FROM transactions WHERE customer_id=? ORDER BY id DESC LIMIT 1', [entry.customer_id])[0];
    dbRun(`UPDATE ${table} SET settled=1, settled_tx_id=? WHERE id=?`, [newTx?.id || 0, entry.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [entry.customer_id, 'bank_settle', `تسوية: ${type === 'payment' ? 'دفعة' : 'دين'} ${amount} ₪ من البنك`]);
  });
  res.json({ success: true });
});

// مقترح 5 — Reconciliation report: ledger vs bank per customer
app.get('/api/bank/reconcile', PERM.VIEW_BANK, (req, res) => {
  const scope = bankAccountScope(req);
  const accSql = scope ? ` AND account_id IN (${scope.ph})` : '';
  const customers = dbAll("SELECT id, name, phone, bank_name FROM customers WHERE status='approved'");
  const report = customers.map(c => {
    const ledger = dbGet(
      "SELECT COALESCE(SUM(CASE WHEN type='debt' THEN amount ELSE -amount END),0) AS debt FROM transactions WHERE customer_id=?",
      [c.id]);
    const bankRecv = dbGet(
      `SELECT COALESCE(SUM(recv),0) AS total FROM bank_tx WHERE customer_id=? AND recv IS NOT NULL${accSql}`,
      scope ? [c.id, ...scope.ids] : [c.id]);
    const bankRecvMan = dbGet(
      "SELECT COALESCE(SUM(recv),0) AS total FROM bank_manual WHERE customer_id=? AND recv IS NOT NULL", [c.id]);
    const settledAmt = dbGet(
      "SELECT COALESCE(SUM(CASE WHEN type='payment' THEN amount ELSE 0 END),0) AS total FROM transactions WHERE customer_id=? AND created_by='bank'",
      [c.id]);
    const unlinkedCount = dbGet(
      `SELECT COUNT(*) AS n FROM bank_tx WHERE customer_id=? AND settled=0${accSql}`,
      scope ? [c.id, ...scope.ids] : [c.id]);

    const totalBankRecv = (bankRecv?.total || 0) + (bankRecvMan?.total || 0);
    const debt = ledger?.debt || 0;
    const diff = debt - (settledAmt?.total || 0); // remaining after settled

    return {
      customer_id: c.id,
      name: c.name,
      bank_name: c.bank_name || null,
      phone: c.phone,
      ledger_debt: debt,
      bank_total_recv: totalBankRecv,
      bank_settled: settledAmt?.total || 0,
      remaining: diff,
      unlinked_tx: unlinkedCount?.n || 0,
      status: diff <= 0 ? 'clear' : totalBankRecv > 0 ? 'partial' : 'no_bank'
    };
  }).filter(r => r.ledger_debt > 0 || r.bank_total_recv > 0);

  res.json(report);
});

// Pending (unlinked) bank transactions
app.get('/api/bank/pending-links', PERM.VIEW_BANK, (req, res) => {
  const scope = bankAccountScope(req);
  const accSql = scope ? ` AND account_id IN (${scope.ph})` : '';
  if (req.query.count) { // عدّاد فقط (للشارة) دون إرسال القائمة كاملة
    const n1 = dbGet(`SELECT COUNT(*) AS c FROM bank_tx WHERE customer_id IS NULL AND (recv IS NOT NULL OR paid IS NOT NULL)${accSql}`, scope ? scope.ids : []);
    const n2 = dbGet("SELECT COUNT(*) AS c FROM bank_manual WHERE customer_id IS NULL");
    return res.json({ count: (n1 ? n1.c : 0) + (n2 ? n2.c : 0) });
  }
  const txPending  = dbAll(`SELECT 'bank_tx' AS tbl, id, name, recv, paid, tx_date, src, file_name FROM bank_tx WHERE customer_id IS NULL AND (recv IS NOT NULL OR paid IS NOT NULL)${accSql} ORDER BY sort_ms DESC`, scope ? scope.ids : []);
  const manPending = dbAll("SELECT 'bank_manual' AS tbl, id, name, recv, paid, tx_date, '' AS src, '' AS file_name FROM bank_manual WHERE customer_id IS NULL ORDER BY sort_ms DESC");
  res.json([...txPending, ...manPending]);
});

// Get bank transactions linked to a specific customer (for customer detail view)
app.get('/api/bank/customer/:id', PERM.VIEW_BANK, (req, res) => {
  const cid = req.params.id;
  const txs    = dbAll("SELECT 'bank_tx' AS tbl, id, name, recv, paid, tx_date, tx_time, src, file_name, match_conf, settled, settled_tx_id, customer_id FROM bank_tx WHERE customer_id=? ORDER BY sort_ms DESC", [cid]);
  const manual = dbAll("SELECT 'bank_manual' AS tbl, id, name, recv, paid, tx_date, tx_time, '' AS src, '' AS file_name, match_conf, settled, settled_tx_id, customer_id FROM bank_manual WHERE customer_id=? ORDER BY sort_ms DESC", [cid]);
  res.json([...txs, ...manual]);
});

// ═══════════════════════════════════════════════════
// ════ السجل الدائم — bank_identity CRUD ════════════
// ═══════════════════════════════════════════════════

// GET /api/bank/identity — جلب كل السجلات مع اسم الزبون
app.get('/api/bank/identity', PERM.VIEW_BANK, (req, res) => {
  const rows = dbAll(`
    SELECT bi.id, bi.customer_id, bi.bank_name, bi.src, bi.alias,
           bi.created_at, bi.updated_at, c.name AS customer_name
    FROM bank_identity bi
    JOIN customers c ON c.id = bi.customer_id
    ORDER BY c.name, bi.src, bi.bank_name
  `);
  res.json(rows);
});

// GET /api/bank/identity/customer/:id — سجلات زبون معين
app.get('/api/bank/identity/customer/:id', PERM.VIEW_BANK, (req, res) => {
  const rows = dbAll(
    'SELECT * FROM bank_identity WHERE customer_id=? ORDER BY src, bank_name',
    [req.params.id]
  );
  res.json(rows);
});

// POST /api/bank/identity — إضافة سجل جديد أو تحديث إذا موجود (UPSERT)
app.post('/api/bank/identity', PERM.EDIT_BANK, (req, res) => {
  const { customer_id, bank_name, src = '', alias = '' } = req.body;
  if (!customer_id || !bank_name) return res.status(400).json({ error: 'customer_id و bank_name مطلوبان' });
  const cust = dbGet('SELECT id, name FROM customers WHERE id=?', [customer_id]);
  if (!cust) return res.status(404).json({ error: 'الزبون غير موجود' });
  dbBatch(() => {
    dbRun(`
      INSERT INTO bank_identity (customer_id, bank_name, src, alias)
      VALUES (?, ?, ?, ?)
      ON CONFLICT(customer_id, bank_name) DO UPDATE SET
        src = excluded.src,
        alias = excluded.alias,
        updated_at = datetime('now','localtime')
    `, [customer_id, bank_name.trim(), src.trim(), alias.trim()]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [customer_id, 'bank_identity_add', `سجل دائم: "${bank_name}" (${src||'عام'})`]);
  });
  saveDB();
  const row = dbGet('SELECT * FROM bank_identity WHERE customer_id=? AND bank_name=?', [customer_id, bank_name.trim()]);
  res.json({ success: true, row });
});

// PUT /api/bank/identity/:id — تعديل سجل موجود
app.put('/api/bank/identity/:id', PERM.EDIT_BANK, (req, res) => {
  const { bank_name, src, alias } = req.body;
  const existing = dbGet('SELECT * FROM bank_identity WHERE id=?', [req.params.id]);
  if (!existing) return res.status(404).json({ error: 'السجل غير موجود' });
  dbBatch(() => {
    dbRun(`UPDATE bank_identity SET
      bank_name  = COALESCE(?, bank_name),
      src        = COALESCE(?, src),
      alias      = COALESCE(?, alias),
      updated_at = datetime('now','localtime')
      WHERE id=?`,
      [bank_name ? bank_name.trim() : null,
       src  !== undefined ? src.trim()  : null,
       alias !== undefined ? alias.trim() : null,
       req.params.id]);
    dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
      [existing.customer_id, 'bank_identity_edit',
       `تعديل سجل دائم: "${existing.bank_name}" → "${bank_name||existing.bank_name}"`]);
  });
  saveDB();
  const row = dbGet('SELECT * FROM bank_identity WHERE id=?', [req.params.id]);
  res.json({ success: true, row });
});

// DELETE /api/bank/identity/:id — حذف سجل واحد
app.delete('/api/bank/identity/:id', PERM.EDIT_BANK, (req, res) => {
  const existing = dbGet('SELECT * FROM bank_identity WHERE id=?', [req.params.id]);
  if (!existing) return res.status(404).json({ error: 'السجل غير موجود' });
  dbRunSave('DELETE FROM bank_identity WHERE id=?', [req.params.id]);
  dbRun('INSERT INTO audit_log (customer_id,action,details) VALUES(?,?,?)',
    [existing.customer_id, 'bank_identity_del', `حذف سجل دائم: "${existing.bank_name}"`]);
  saveDB();
  res.json({ success: true });
});

// ─── helper داخلي: إضافة/تحديث السجل الدائم تلقائياً عند الربط ───
function upsertBankIdentity(customer_id, bank_name, src) {
  if (!customer_id || !bank_name) return;
  try {
    // جلب alias من bank_aliases إن وُجد
    const aliasRow = dbGet('SELECT alias FROM bank_aliases WHERE original_name=?', [bank_name]);
    const alias = aliasRow ? aliasRow.alias : '';
    dbRun(`
      INSERT INTO bank_identity (customer_id, bank_name, src, alias)
      VALUES (?, ?, ?, ?)
      ON CONFLICT(customer_id, bank_name) DO UPDATE SET
        src       = CASE WHEN excluded.src != '' THEN excluded.src ELSE src END,
        alias     = CASE WHEN excluded.alias != '' THEN excluded.alias ELSE alias END,
        updated_at = datetime('now','localtime')
    `, [customer_id, bank_name.trim(), (src || '').trim(), alias]);
  } catch(e) { console.warn('[upsertBankIdentity]', e.message); }
}


setInterval(()=>{ try{ db.run("DELETE FROM temp_tokens WHERE expires_at < datetime('now')"); saveDB(); }catch(e){} }, 60*60*1000);

// ═══ نسخ احتياطي محلي يومي (آخر 7 نسخ) داخل مجلد بيانات التطبيق ═══
function localBackup(){
  try {
    const dir = path.join(DATA_DIR, 'backups'); fs.mkdirSync(dir, { recursive: true });
    const dst = path.join(dir, 'debt_manager-' + new Date().toISOString().slice(0,10) + '.db');
    if (fs.existsSync(DB_PATH)) fs.copyFileSync(DB_PATH, dst);
    fs.readdirSync(dir).filter(f => f.endsWith('.db')).sort().slice(0, -7).forEach(f => fs.unlinkSync(path.join(dir, f)));
  } catch (e) { console.warn('[backup]', e.message); }
}
setTimeout(localBackup, 30 * 1000);
setInterval(localBackup, 6 * 60 * 60 * 1000);
// تنزيل ملف القاعدة كاملاً — للمدير الرئيسي فقط
app.get('/api/admin/backup', requireMaster, (req, res) => {
  res.download(DB_PATH, 'debt_manager-' + new Date().toISOString().slice(0,10) + '.db');
});

const PORT=process.env.PORT||3000;
initDB().then(()=>{
  app.listen(PORT,process.env.HOST||'0.0.0.0',()=>{
    if (global.onServerReady) global.onServerReady();
    console.log('\n==========================================');
    console.log('   Debt Manager v2 - Ready!');
    console.log('==========================================');
    const base=getBaseUrl();
    const ip=getIP();
    console.log('  Admin    : http://localhost:'+PORT+'/admin.html');
    console.log('  Hostname : '+base+'/admin.html  ← ثابت دائماً');
    console.log('  IP       : http://'+ip+':'+PORT+'/admin.html');
    console.log('  Customer : '+base+'/join');
    console.log('==========================================\n');
  });
});
