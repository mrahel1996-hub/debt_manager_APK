// قائمة المسارات المسموحة للزبائن فقط (نفس الملف في الوسيط وفي تطبيق المسؤول)
// أي مسار غير موجود هنا يُرفض — ومنها كل مسارات المسؤول (الموافقة، الحذف، الإعدادات، النسخ الاحتياطي...)
const RULES = [
  ['GET',  /^\/api\/settings$/],
  ['GET',  /^\/api\/categories$/],
  ['GET',  /^\/api\/c\/[A-Za-z0-9_-]{4,128}$/],
  ['GET',  /^\/api\/customers\/pqr\/[A-Za-z0-9_-]{4,128}$/],
  ['POST', /^\/api\/customers$/],
  ['GET',  /^\/api\/customers\/\d{1,12}\/transactions$/],
  ['POST', /^\/api\/transactions$/],
  ['GET',  /^\/api\/messages$/],
  ['GET',  /^\/api\/customer-messages$/],
  ['POST', /^\/api\/customer-messages$/],
  ['POST', /^\/api\/customer-identity\/(login|set-pin)$/],
  ['GET',  /^\/api\/customer-identity\/(whoami|household)$/],
  ['GET',  /^\/api\/push\/vapid-public-key$/],
  ['POST', /^\/api\/push\/(subscribe|unsubscribe)$/],
  ['GET',  /^\/customer-events$/],
];
const BLOCKED_QUERY = ['device_uuid', 'admin_uuid'];

function isAllowed(method, rawUrl) {
  let u;
  try { u = new URL(rawUrl, 'http://x'); } catch (e) { return false; }
  if (u.pathname.includes('..') || u.pathname.includes('//')) return false;
  for (const k of BLOCKED_QUERY) if (u.searchParams.has(k)) return false;
  const ok = RULES.some(([m, re]) => m === method && re.test(u.pathname));
  if (!ok) return false;
  // قراءة الرسائل بلا customer_id تعيد رسائل الجميع — ممنوعة على الزبائن
  if ((u.pathname === '/api/messages' || (u.pathname === '/api/customer-messages' && method === 'GET')) && !/^\d{1,12}$/.test(u.searchParams.get('customer_id') || '')) return false;
  return true;
}
module.exports = { isAllowed };
