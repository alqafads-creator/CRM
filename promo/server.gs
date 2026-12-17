// ===== ترويج قاف – الخادم (مشروع Google منفصل عن برنامج قاف) =====
// المفتاح السري لـ Meta محفوظ بخصائص السكربت باسم META_TOKEN (يلصقه المدير بنفسه). ما ينكتب بالكود أبد.
// الدخول برموز برنامج قاف نفسها: يقرا جدول «المستخدمين» قراءة بس، وما يعدل عليه.
const BM_ID = '151179427309042';            // مدير أعمال «شركة قاف» فقط
const USERS_FILE = '1p86cHti9zcxG6iQw2eov1vz93l6Bt4p5AOM8l7j5rIY';
const GRAPH = 'https://graph.facebook.com/v25.0/';

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, app: 'qaf-promo', linked: !!token_() }); }
function token_() { return PropertiesService.getScriptProperties().getProperty('META_TOKEN') || ''; }

// ---- الدخول ----
function who_(pin) {
  pin = String(pin || '').trim(); if (!pin) return null;
  const c = CacheService.getScriptCache(); let rows = c.get('pr_users');
  if (!rows) {
    const sh = SpreadsheetApp.openById(USERS_FILE).getSheetByName('المستخدمين');
    rows = JSON.stringify(sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 5).getDisplayValues());
    c.put('pr_users', rows, 300);
  }
  const r = JSON.parse(rows).find(x => String(x[1]).trim() === pin && String(x[3]).trim() !== 'لا');
  if (!r) return null;
  const role = String(r[2]).trim(), dept = String(r[4] || '').trim(), name = String(r[0]).trim();
  if (role === 'admin') return { name: name, boss: true };
  if (dept === 'الترويج') return { name: name, boss: false };
  return null; // البرنامج لقسم الترويج والإدارة بس
}

// ---- Meta ----
// كوكل أحياناً يرفض الطلب إذا تكرر بسرعة («حركة زيارات كبيرة») — نعيد المحاولة بعد استراحة قصيرة
function fetchRetry_(url, opt) {
  for (let t = 0; ; t++) {
    try { return UrlFetchApp.fetch(url, opt); }
    catch (e) { if (t >= 3) throw e; Utilities.sleep(1500 * (t + 1)); }
  }
}
function graph_(path, params) {
  const q = Object.keys(params || {}).map(k => k + '=' + encodeURIComponent(params[k])).join('&');
  const r = fetchRetry_(GRAPH + path + (q ? '?' + q : ''), { headers: { Authorization: 'Bearer ' + token_() }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '{}'); if (j.error) throw new Error('Meta: ' + (j.error.error_user_msg || j.error.message));
  return j;
}
function graphAll_(path, params) { // كل الصفحات
  let j = graph_(path, params), out = (j.data || []).slice(), n = 0;
  while (j.paging && j.paging.next && n++ < 20) { const r = fetchRetry_(j.paging.next, { muteHttpExceptions: true }); j = JSON.parse(r.getContentText() || '{}'); if (j.error) break; out = out.concat(j.data || []); }
  return out;
}
function accounts_() {
  const f = { fields: 'id,name,account_status,disable_reason,currency,amount_spent,balance', limit: 200 };
  const seen = {}, all = [];
  ['owned_ad_accounts', 'client_ad_accounts'].forEach(e => { try { graphAll_(BM_ID + '/' + e, f).forEach(a => { if (!seen[a.id]) { seen[a.id] = 1; all.push(a); } }); } catch (x) {} });
  return all;
}
// الحملات: الشغالة والواكفة والمرفوضة + اللي خلصت خلال آخر يومين — بطلبات مجمّعة (50 حساب بالطلب)
function campaigns_() {
  const c = CacheService.getScriptCache(), hit = c.get('pr_camps'); if (hit) return JSON.parse(hit);
  const accs = accounts_(), out = [];
  const fields = 'name,effective_status,status,objective,daily_budget,lifetime_budget,start_time,stop_time,updated_time,' +
    'insights.date_preset(maximum){spend,reach,actions,cost_per_action_type},insights.date_preset(today).as(today){spend}';
  // طلب GET لكل حساب، 10 حسابات سوية (fetchAll) — طلبات POST المجمّعة كوكل يرفضها أحياناً
  const filt = encodeURIComponent(JSON.stringify([{ field: 'effective_status', operator: 'IN', value: ['ACTIVE', 'PAUSED', 'WITH_ISSUES', 'DISAPPROVED', 'IN_PROCESS', 'PENDING_REVIEW', 'CAMPAIGN_PAUSED', 'ADSET_PAUSED'] }]));
  const hdr = { Authorization: 'Bearer ' + token_() };
  for (let i = 0; i < accs.length; i += 10) {
    if (i) Utilities.sleep(300);
    const part = accs.slice(i, i + 10);
    const reqs = part.map(a => ({ url: GRAPH + a.id + '/campaigns?limit=50&fields=' + encodeURIComponent(fields) + '&filtering=' + filt, headers: hdr, muteHttpExceptions: true }));
    let res;
    for (let t = 0; ; t++) { try { res = UrlFetchApp.fetchAll(reqs); break; } catch (e) { if (t >= 3) throw e; Utilities.sleep(2000 * (t + 1)); } }
    res.forEach((r, k) => {
      if (r.getResponseCode() !== 200) return; const a = part[k], body = JSON.parse(r.getContentText() || '{}');
      (body.data || []).forEach(cp => out.push({ acc: a.id, accName: a.name, accStatus: a.account_status, disable: a.disable_reason, cur: a.currency, id: cp.id, name: cp.name, st: cp.effective_status, obj: cp.objective,
        daily: cp.daily_budget ? Number(cp.daily_budget) / 100 : 0, life: cp.lifetime_budget ? Number(cp.lifetime_budget) / 100 : 0, start: cp.start_time, stop: cp.stop_time,
        total: cp.insights && cp.insights.data && cp.insights.data[0] ? Number(cp.insights.data[0].spend) : 0, today: cp.today && cp.today.data && cp.today.data[0] ? Number(cp.today.data[0].spend) : 0,
        ins: cp.insights && cp.insights.data ? cp.insights.data[0] : null }));
    });
  }
  const res = { at: new Date().toISOString(), accounts: accs.length, camps: out };
  try { c.put('pr_camps', JSON.stringify(res), 60); } catch (e) {}
  return res;
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), me = who_(req.pin);
    if (!me) return out_({ ok: false, error: 'الرمز غلط أو ما عندك صلاحية على الترويج' });
    if (req.action === 'login') return out_({ ok: true, name: me.name, boss: me.boss, linked: !!token_() });
    if (!token_()) return out_({ ok: false, error: 'البرنامج بعده ما مربوط بـ Meta' });
    if (req.action === 'campaigns') return out_({ ok: true, data: campaigns_() });
    if (req.action === 'accounts') return out_({ ok: true, accounts: accounts_() });
    return out_({ ok: false, error: 'عملية غير معروفة' });
  } catch (x) { return out_({ ok: false, error: String(x && x.message || x) }); }
}

// زر ▶ للتجربة: يتأكد إن المفتاح شغال ويطبع عدد الحسابات والحملات
function test() { Logger.log(token_() ? 'المفتاح موجود ✓' : 'المفتاح مو موجود ✗'); if (!token_()) return; Logger.log('الحسابات الإعلانية الظاهرة للبرنامج: ' + accounts_().length); const d = campaigns_(); Logger.log('الحسابات: ' + d.accounts + ' · الحملات: ' + d.camps.length); }
function scopes_() { SpreadsheetApp.openById('x'); UrlFetchApp.fetch('x'); }
