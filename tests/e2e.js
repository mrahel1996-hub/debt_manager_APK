const { spawn } = require('child_process');
const fs = require('fs');
const KEY = 'k'.repeat(8) + 'abcdefghijklmnopqrstuvwxyz0123456789';
const root = require('path').resolve(__dirname, '..');
fs.rmSync('/tmp/t1', { recursive: true, force: true });
const relay = spawn('node', ['server.js'], { cwd: root + '/relay', env: { ...process.env, RELAY_KEY: KEY, PORT: '4000' } });
const phone = spawn(process.env.NODE_BIN || 'node', ['index.js'], { cwd: process.env.PHONE_DIR || (root + '/admin-app/www/nodejs'), env: { ...process.env, RELAY_URL: 'http://127.0.0.1:4000', RELAY_KEY: KEY, DATA_DIR: '/tmp/t1' } });
let logs = '';
for (const p of [relay, phone]) { p.stdout.on('data', d => logs += d); p.stderr.on('data', d => logs += d); }
const sleep = ms => new Promise(r => setTimeout(r, ms));
const R = 'http://127.0.0.1:4000', L = 'http://127.0.0.1:3000';
let pass = 0, fail = 0;
function check(name, cond, extra) { if (cond) { pass++; console.log('✔', name); } else { fail++; console.log('✘', name, extra ?? ''); } }
async function j(url, opt = {}) { const r = await fetch(url, opt); let b; const t = await r.text(); try { b = JSON.parse(t); } catch { b = t; } return { s: r.status, b }; }
const post = (url, body, headers = {}) => j(url, { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify(body) });

(async () => {
  try {
    for (let i = 0; i < 40; i++) { try { const h = await j(R + '/health'); const l = await fetch(L + '/api/settings'); if (h.b.phone && l.ok) break; } catch {} await sleep(500); }
    check('الهاتف متصل بالوسيط', (await j(R + '/health')).b.phone === true, logs);
    // تهيئة المسؤول محلياً
    const ADM = 'adm_test_1';
    check('إعداد المسؤول', (await post(L + '/api/admin/setup', { password: 'pass1234', device_name: 'test', uuid: ADM })).b.success);
    // تسجيل زبونين عبر الوسيط
    const reg = async (n, ph, uuid) => post(R + '/api/customers', { uuid, phone: ph, name: n, pin: '7391' });
    const c1 = await reg('احمد خالد', '0599123456', 'cust-uuid-1'); const c2 = await reg('محمد علي', '0598765432', 'cust-uuid-2');
    check('تسجيل زبون 1 عبر الوسيط', c1.b.customer?.id, JSON.stringify(c1));
    check('تسجيل زبون 2 عبر الوسيط', c2.b.customer?.id, JSON.stringify(c2));
    const id1 = c1.b.customer.id, id2 = c2.b.customer.id;
    // موافقة المسؤول محلياً
    check('موافقة المسؤول', (await j(L + `/api/customers/${id1}/approve`, { method: 'PUT', headers: { 'x-device-uuid': ADM } })).b.success);
    await j(L + `/api/customers/${id2}/approve`, { method: 'PUT', headers: { 'x-device-uuid': ADM } });
    const who = await j(R + '/api/customer-identity/whoami', { headers: { 'x-customer-uuid': 'cust-uuid-1' } });
    check('whoami عبر الوسيط (approved)', who.b?.customer?.status === 'approved', JSON.stringify(who));
    // فتح SSE للزبون 1 وللزبون 2
    const events = { 1: [], 2: [] };
    const open = async (n, uuid) => { const ctl = new AbortController(); const r = await fetch(R + '/customer-events?uuid=' + uuid, { signal: ctl.signal }); (async () => { const rd = r.body.getReader(); const dec = new TextDecoder(); try { for (;;) { const { value, done } = await rd.read(); if (done) break; events[n].push(dec.decode(value)); } } catch {} })(); return { ctl, status: r.status, ct: r.headers.get('content-type') }; };
    const s1 = await open(1, 'cust-uuid-1'), s2 = await open(2, 'cust-uuid-2');
    check('SSE يعمل عبر الوسيط', s1.status === 200 && /event-stream/.test(s1.ct), JSON.stringify(s1.status));
    await sleep(500);
    // المسؤول يضيف دين للزبون 1
    const tx = await post(L + '/api/transactions', { customer_id: id1, type: 'debt', amount: 25, description: 'اختبار', created_by: 'admin', device_uuid: ADM }, { 'x-device-uuid': ADM });
    await sleep(700);
    const e1 = events[1].join(''), e2 = events[2].join('');
    check('الزبون 1 يستقبل حدث دينه', /admin_added_transaction/.test(e1), e1);
    check('الزبون 2 لا يستقبل حدث دين غيره', !/admin_added_transaction/.test(e2) && !/25/.test(e2), e2);
    s1.ctl.abort(); s2.ctl.abort();
    // قراءة المعاملات للزبون عبر الوسيط
    const t1 = await j(R + `/api/customers/${id1}/transactions`, { headers: { 'x-customer-uuid': 'cust-uuid-1' } });
    check('الزبون يرى معاملاته', Array.isArray(t1.b) ? t1.b.length === 1 : (t1.b?.transactions || t1.b?.length) , JSON.stringify(t1).slice(0, 200));
    const t2 = await j(R + `/api/customers/${id1}/transactions`, { headers: { 'x-customer-uuid': 'cust-uuid-2' } });
    check('الزبون 2 لا يرى معاملات الزبون 1', t2.s === 403 || t2.s === 401, JSON.stringify(t2).slice(0, 160));
    // ── المحجوب ──
    const blocked = [
      ['GET', '/events'], ['GET', '/api/customers'], ['GET', '/api/customers/pending'], ['POST', '/api/admin/login'],
      ['PUT', `/api/customers/${id1}/approve`], ['DELETE', `/api/customers/${id1}`], ['PUT', '/api/settings'],
      ['GET', '/api/admin/backup'], ['GET', '/api/admin/status'], ['GET', '/admin.html'], ['GET', '/api/messages'],
      ['GET', '/api/customer-messages'], ['GET', `/api/transactions/1`], ['DELETE', '/api/transactions/1'], ['GET', '/api/admin/devices'],
      ['GET', `/api/customers/${id1}/transactions?device_uuid=${ADM}`], ['GET', '/api/ip'], ['GET', '/debt_manager.db'],
    ];
    for (const [m, p] of blocked) { const r = await j(R + p, { method: m, headers: { 'x-device-uuid': ADM } }); check(`محجوب ${m} ${p}`, r.s === 404 || r.s === 429, r.s); }
    // مسؤول مزيّف عبر الجسم
    const forged = await post(R + '/api/transactions', { customer_id: id1, type: 'payment', amount: 25, description: 'تسديد مزيف', device_uuid: ADM, created_by: 'admin' }, { 'x-customer-uuid': 'cust-uuid-2' });
    const bal = await j(L + `/api/customers/${id1}`, { headers: { 'x-device-uuid': ADM } });
    check('تسديد مزيف بهوية مسؤول لا ينجح', JSON.stringify(bal.b).includes('25') && !/تسديد مزيف/.test(JSON.stringify(await j(L + `/api/customers/${id1}/transactions`, { headers: { 'x-device-uuid': ADM } }))), JSON.stringify(forged));
    // رسائل: دردشة زبون 1 من زبون 2 ممنوعة
    const ch = await j(R + `/api/messages?customer_id=${id1}&chat=1`, { headers: { 'x-customer-uuid': 'cust-uuid-2' } });
    check('دردشة زبون آخر ممنوعة', ch.s === 403, JSON.stringify(ch));
    const ch2 = await j(R + `/api/messages?customer_id=${id1}&chat=1`, { headers: { 'x-customer-uuid': 'cust-uuid-1' } });
    check('دردشة الزبون نفسه تعمل', ch2.s === 200 && Array.isArray(ch2.b), JSON.stringify(ch2));
    const sm = await post(R + '/api/customer-messages', { customer_id: id1, message: 'مرحبا' }, { 'x-customer-uuid': 'cust-uuid-1' });
    check('زبون يرسل رسالة عبر الوسيط', sm.s === 200, JSON.stringify(sm));
    // الواجهة الثابتة
    const page = await fetch(R + '/join'); const html = await page.text();
    check('الوسيط يخدم customer.html المعدّلة', page.status === 200 && html.includes('/customer-events'));
    check('لا admin.html على الوسيط', (await fetch(R + '/admin.html')).status === 404);
    // النسخ الاحتياطي المحلي متاح للمسؤول محلياً فقط
    const bk = await fetch(L + '/api/admin/backup?device_uuid=' + ADM); check('تنزيل النسخة محلياً للمسؤول', bk.status === 200);
    // انقطاع الهاتف
    phone.kill(); await sleep(1500);
    const off = await j(R + '/api/settings'); check('الوسيط يعيد 503 عند انقطاع الهاتف', off.s === 503 && off.b.offline, JSON.stringify(off));
  } catch (e) { console.log('ERR', e); fail++; }
  console.log(`\nالنتيجة: ${pass} نجح، ${fail} فشل`);
  if (fail) console.log('--- logs ---\n' + logs.slice(-2500));
  relay.kill(); phone.kill(); process.exit(fail ? 1 : 0);
})();
