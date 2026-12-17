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
  if (role === 'admin') return { name: name, boss: true, staff: staffList_(rows) };
  if (dept === 'الترويج') return { name: name, boss: false, staff: staffList_(rows) };
  return null; // البرنامج لقسم الترويج والإدارة بس
}

function staffList_(rows) { // موظفات قسم الترويج (للتعيين والفلتر)
  return JSON.parse(rows).filter(x => String(x[4] || '').trim() === 'الترويج' && String(x[3]).trim() !== 'لا').map(x => String(x[0]).trim()).filter((v, i, a) => v && a.indexOf(v) === i);
}
// تعيين الحملات للموظفات: محفوظ بخصائص السكربت {رقم الحملة: اسم الموظفة}
function assigns_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_assign') || '{}'); } catch (e) { return {}; } }
function assign_(id, staff, me) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const m = assigns_(); id = String(id);
    if (!me.boss && m[id] && m[id] !== me.name) throw new Error('هاي الحملة معيّنة لموظفة ثانية');
    if (!me.boss) staff = me.name;
    if (staff) m[id] = staff; else delete m[id];
    PropertiesService.getScriptProperties().setProperty('pr_assign', JSON.stringify(m));
    return m[id] || '';
  } finally { lock.releaseLock(); }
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
  while (j.paging && j.paging.next && n++ < 40) { const r = fetchRetry_(j.paging.next, { headers: { Authorization: 'Bearer ' + token_() }, muteHttpExceptions: true }); j = JSON.parse(r.getContentText() || '{}'); if (j.error) { Logger.log('Meta paging: ' + j.error.message); break; } out = out.concat(j.data || []); }
  return out;
}
function accounts_(force) {
  const cc = CacheService.getScriptCache(), h = !force && cc.get('pr_accs'); if (h) return JSON.parse(h);
  const f = { fields: 'id,name,account_status,disable_reason,currency,amount_spent,balance', limit: 200 };
  const seen = {}, all = [];
  ['owned_ad_accounts', 'client_ad_accounts'].forEach(e => { try { graphAll_(BM_ID + '/' + e, f).forEach(a => { if (!seen[a.id]) { seen[a.id] = 1; all.push(a); } }); } catch (x) {} });
  try { cc.put('pr_accs', JSON.stringify(all), 600); } catch (e) {}
  return all;
}
// الحملات: الشغالة + المرفوضة + اللي بيها مشكلة + قيد المراجعة (الواكفة والمنتهية ما تنجاب)
// خطوتين حتى تطلع القائمة بسرعة: 1) الحملات بلا أرقام (طلب لكل 25 حساب)  2) الأرقام (الصرف والنتائج) بطلبات متوازية
const LIVE = ['ACTIVE', 'WITH_ISSUES', 'DISAPPROVED', 'IN_PROCESS', 'PENDING_REVIEW'];
function campaigns_(force) {
  const c = CacheService.getScriptCache(), hit = !force && c.get('pr_camps'); if (hit) return JSON.parse(hit);
  const cf = 'name,effective_status,objective,daily_budget,lifetime_budget,start_time,stop_time';
  const f = { fields: 'id,name,account_status,disable_reason,currency,campaigns.effective_status(' + JSON.stringify(LIVE) + ').limit(50){' + cf + '}', limit: 50 };
  const seen = {}, accs = [], out = [];
  ['owned_ad_accounts', 'client_ad_accounts'].forEach(e => {
    graphAll_(BM_ID + '/' + e, f).forEach(a => {
      if (seen[a.id]) return; seen[a.id] = 1; accs.push(a);
      ((a.campaigns && a.campaigns.data) || []).forEach(cp => out.push({ acc: a.id, accName: a.name, accStatus: a.account_status, disable: a.disable_reason, cur: a.currency, id: cp.id, name: cp.name, st: cp.effective_status, obj: cp.objective,
        daily: cp.daily_budget ? Number(cp.daily_budget) / 100 : 0, life: cp.lifetime_budget ? Number(cp.lifetime_budget) / 100 : 0, start: cp.start_time, stop: cp.stop_time }));
    });
  });
  const res = { at: new Date().toISOString(), accounts: accs.length, camps: out };
  try { c.put('pr_camps', JSON.stringify(res), 60); } catch (e) {}
  return res;
}
// الأرقام من بداية كل حملة: {رقم الحملة: {spend, reach, actions, cost_per_action_type}}
function insights_(force) {
  const c = CacheService.getScriptCache(), hit = !force && c.get('pr_ins'); if (hit) return JSON.parse(hit);
  const ids = {}; campaigns_(false).camps.forEach(x => ids[x.acc] = 1);
  const accs = Object.keys(ids), hdr = { Authorization: 'Bearer ' + token_() }, map = {};
  const filt = encodeURIComponent(JSON.stringify([{ field: 'campaign.effective_status', operator: 'IN', value: LIVE }]));
  for (let i = 0; i < accs.length; i += 25) {
    const part = accs.slice(i, i + 25);
    const reqs = part.map(a => ({ url: GRAPH + a + '/insights?level=campaign&date_preset=maximum&limit=100&fields=campaign_id,spend,reach,actions,cost_per_action_type&filtering=' + filt, headers: hdr, muteHttpExceptions: true }));
    let res; for (let t = 0; ; t++) { try { res = UrlFetchApp.fetchAll(reqs); break; } catch (e) { if (t >= 3) throw e; Utilities.sleep(1500 * (t + 1)); } }
    res.forEach(r => { if (r.getResponseCode() !== 200) return; (JSON.parse(r.getContentText() || '{}').data || []).forEach(d => map[d.campaign_id] = { spend: d.spend, reach: d.reach, actions: d.actions, cost_per_action_type: d.cost_per_action_type }); });
  }
  try { c.put('pr_ins', JSON.stringify(map), 300); } catch (e) {}
  return map;
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), me = who_(req.pin);
    if (!me) return out_({ ok: false, error: 'الرمز غلط أو ما عندك صلاحية على الترويج' });
    if (req.action === 'login') return out_({ ok: true, name: me.name, boss: me.boss, staff: me.staff, linked: !!token_() });
    if (!token_()) return out_({ ok: false, error: 'البرنامج بعده ما مربوط بـ Meta' });
    if (req.action === 'campaigns') { const d = campaigns_(!!req.force), m = assigns_(); d.camps.forEach(x => x.staff = m[x.id] || ''); return out_({ ok: true, data: d }); }
    if (req.action === 'insights') return out_({ ok: true, ins: insights_(!!req.force) });
    if (req.action === 'assign') return out_({ ok: true, staff: assign_(req.id, req.staff, me) });
    if (req.action === 'accounts') return out_({ ok: true, accounts: accounts_() });
    return out_({ ok: false, error: 'عملية غير معروفة' });
  } catch (x) { return out_({ ok: false, error: String(x && x.message || x) }); }
}

// زر ▶ للتجربة: يتأكد إن المفتاح شغال ويطبع عدد الحسابات والحملات
function test() { Logger.log(token_() ? 'المفتاح موجود ✓' : 'المفتاح مو موجود ✗'); if (!token_()) return; Logger.log('الحسابات الإعلانية الظاهرة للبرنامج: ' + accounts_(true).length); let t0 = Date.now(); const d = campaigns_(true); Logger.log('وقت جلب الحملات: ' + Math.round((Date.now() - t0) / 1000) + ' ثانية'); t0 = Date.now(); const ins = insights_(true); Logger.log('وقت جلب الأرقام: ' + Math.round((Date.now() - t0) / 1000) + ' ثانية · ' + Object.keys(ins).length + ' حملة بيها أرقام'); Logger.log('الحسابات: ' + d.accounts + ' · الحملات: ' + d.camps.length); }
// فحص السرعة (للتطوير)
function diag() {
  const T = (lab, fn) => { const t = Date.now(); try { const r = fn(); Logger.log(lab + ': ' + ((Date.now() - t) / 1000) + 's · ' + r); return r; } catch (e) { Logger.log(lab + ' ✗ ' + ((Date.now() - t) / 1000) + 's · ' + e.message); } };
  const accs = T('قائمة الحسابات', () => accounts_(true).length) && accounts_(false);
  const hdr = { Authorization: 'Bearer ' + token_() }, st = encodeURIComponent(JSON.stringify(LIVE));
  const camps = [];
  T('حملات كل الحسابات بالتوازي (بلا أرقام)', () => {
    for (let i = 0; i < accs.length; i += 50) {
      const part = accs.slice(i, i + 50);
      UrlFetchApp.fetchAll(part.map(a => ({ url: GRAPH + a.id + '/campaigns?limit=50&effective_status=' + st + '&fields=id', headers: hdr, muteHttpExceptions: true })))
        .forEach(r => (JSON.parse(r.getContentText() || '{}').data || []).forEach(x => camps.push(x.id)));
    }
    return camps.length + ' حملة';
  });
  T('أرقام الحملات بالأرقام (ids، 50 بالطلب، بالتوازي)', () => {
    const reqs = []; for (let i = 0; i < camps.length; i += 50) reqs.push({ url: GRAPH + '?ids=' + camps.slice(i, i + 50).join(',') + '&fields=' + encodeURIComponent('insights.date_preset(maximum){spend,reach,actions,cost_per_action_type}'), headers: hdr, muteHttpExceptions: true });
    let n = 0; UrlFetchApp.fetchAll(reqs).forEach(r => { const j = JSON.parse(r.getContentText() || '{}'); if (j.error) Logger.log(j.error.message); Object.keys(j).forEach(k => { if (j[k] && j[k].insights) n++; }); });
    return n + ' حملة بيها أرقام · ' + reqs.length + ' طلب';
  });
}
function scopes_() { SpreadsheetApp.openById('x'); UrlFetchApp.fetch('x'); }
