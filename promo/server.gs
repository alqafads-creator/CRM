// ===== ترويج قاف – الخادم (مشروع Google منفصل عن برنامج قاف) =====
// المفتاح السري لـ Meta محفوظ بخصائص السكربت باسم META_TOKEN (يلصقه المدير بنفسه). ما ينكتب بالكود أبد.
// الدخول برموز برنامج قاف نفسها: يقرا جدول «المستخدمين» قراءة بس، وما يعدل عليه.
const BM_ID = '151179427309042';            // مدير أعمال «شركة قاف» فقط
const USERS_FILE = '1p86cHti9zcxG6iQw2eov1vz93l6Bt4p5AOM8l7j5rIY';
const GRAPH = 'https://graph.facebook.com/v25.0/', VER = 'v25.0/';

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ ok: true, app: 'qaf-promo', linked: !!token_() }); }
function token_() { return PropertiesService.getScriptProperties().getProperty('META_TOKEN') || ''; }

// ---- الدخول ----
function who_(pin) {
  pin = String(pin || '').trim(); if (!pin) return null;
  const c = CacheService.getScriptCache(), fails = Number(c.get('pr_fails') || 0);
  if (fails >= 10) throw new Error('محاولات كثيرة. انتظر 10 دقايق.');
  let rows = c.get('pr_users');
  if (!rows) {
    const sh = SpreadsheetApp.openById(USERS_FILE).getSheetByName('المستخدمين');
    rows = JSON.stringify(sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 5).getDisplayValues());
    c.put('pr_users', rows, 300);
  }
  const r = JSON.parse(rows).find(x => String(x[1]).trim() === pin && String(x[3]).trim() !== 'لا');
  if (!r) { c.put('pr_fails', String(fails + 1), 600); return null; }
  const role = String(r[2]).trim(), dept = String(r[4] || '').trim(), name = String(r[0]).trim();
  if (role === 'admin') return { name: name, boss: true, staff: staffList_(rows) };
  c.put('pr_fails', String(fails + 1), 600); return null; // الترويج للمدير بس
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
// طلب مجمّع: لحد 50 رابط بطلب واحد. ينرسل لـ graph.facebook.com بلا رقم إصدار، لأن كوكل يحدّ الطلبات على الرابط اللي بي الإصدار
function batch_(rel, tok) {
  const r = fetchRetry_('https://graph.facebook.com', { method: 'post', payload: { batch: JSON.stringify(rel.map(u => ({ method: 'GET', relative_url: VER + u }))), include_headers: 'false' }, headers: { Authorization: 'Bearer ' + (tok || token_()) }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '[]'); if (!Array.isArray(j)) throw new Error('Meta: ' + ((j.error && j.error.message) || 'batch'));
  return j.map(x => x && x.code === 200 ? JSON.parse(x.body || '{}') : null);
}
function batchErr_(rel, tok) { // مثل batch_ بس يرجّع رسالة الخطأ من Meta بدل null
  const r = fetchRetry_('https://graph.facebook.com', { method: 'post', payload: { batch: JSON.stringify(rel.map(u => ({ method: 'GET', relative_url: VER + u }))), include_headers: 'false' }, headers: { Authorization: 'Bearer ' + (tok || token_()) }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '[]'); if (!Array.isArray(j)) throw new Error('Meta: ' + ((j.error && j.error.message) || 'batch'));
  return j.map(x => { let b = {}; try { b = JSON.parse((x && x.body) || '{}'); } catch (e) {} return x && x.code === 200 ? { ok: true, data: b } : { ok: false, err: (b.error && b.error.message) || ('HTTP ' + (x && x.code)) }; });
}
// عدة طلبات مجمّعة سوية (بالتوازي). إذا كوكل رفض، نرجع نرسلها وحدة ورا وحدة
function batchMany_(rel) {
  const chunks = []; for (let i = 0; i < rel.length; i += 50) chunks.push(rel.slice(i, i + 50));
  const opt = (ch) => ({ url: 'https://graph.facebook.com', method: 'post', payload: { batch: JSON.stringify(ch.map(u => ({ method: 'GET', relative_url: VER + u }))), include_headers: 'false' }, headers: { Authorization: 'Bearer ' + token_() }, muteHttpExceptions: true });
  let res;
  try { res = UrlFetchApp.fetchAll(chunks.map(opt)); } catch (e) { return [].concat.apply([], chunks.map(ch => batch_(ch))); }
  const out = [];
  res.forEach((r, i) => {
    let j; try { j = JSON.parse(r.getContentText() || '[]'); } catch (e) { j = null; }
    if (!Array.isArray(j)) { batch_(chunks[i]).forEach(x => out.push(x)); return; }
    j.forEach(x => out.push(x && x.code === 200 ? JSON.parse(x.body || '{}') : null));
  });
  return out;
}
// كتابة على Meta (تعديل/حذف) بطلب مجمّع واحد. ops: [{method:'POST'|'DELETE', url:'رقم?…', body:{…}}]
function metaErr_(e) { // رسالة Meta كاملة: العنوان + التفاصيل + الرقم
  if (!e) return 'ما انحفظ';
  const parts = [e.error_user_title, e.error_user_msg, e.message].filter((v, i, a) => v && a.indexOf(v) === i);
  return parts.join(' · ') + ' [' + (e.code || '') + (e.error_subcode ? '/' + e.error_subcode : '') + ']';
}
function write_(ops, tok) {
  const r = fetchRetry_('https://graph.facebook.com', { method: 'post', payload: { batch: JSON.stringify(ops.map(o => { const q = o.body ? Object.keys(o.body).map(k => k + '=' + encodeURIComponent(o.body[k])).join('&') : ''; return o.method === 'DELETE' ? { method: 'DELETE', relative_url: VER + o.url + (q ? '?' + q : '') } : { method: 'POST', relative_url: VER + o.url, body: q }; })), include_headers: 'false' }, headers: { Authorization: 'Bearer ' + (tok || token_()) }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '[]'); if (!Array.isArray(j)) throw new Error('Meta: ' + ((j.error && (j.error.error_user_msg || j.error.message)) || 'ما انحفظ'));
  return j.map(x => { const b = x && x.body ? JSON.parse(x.body) : {}; if (!x || x.code !== 200) throw new Error('Meta: ' + metaErr_(b.error)); return b; });
}
// صورة المنشور للقطة الشاشة (تنجاب من هنا لأن المتصفح ما يسمح يرسم صور فيسبوك مباشرة)
function imgData_(url) {
  url = String(url || ''); if (!/^https:\/\/[a-z0-9.-]+\.(fbcdn\.net|facebook\.com)\//i.test(url)) throw new Error('رابط صورة غلط');
  const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true }); if (r.getResponseCode() !== 200) throw new Error('الصورة ما انجابت');
  const b = r.getBlob(); return 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
}
// ---- صفحات العملاء: نطلب صلاحية على الصفحة، والعميل يوافق من Meta ----
function pageId_(link) {
  link = String(link || '').trim(); if (/^\d{6,}$/.test(link)) return link;
  let m = link.match(/[?&]id=(\d{6,})/); if (m) return m[1];
  m = link.match(/facebook\.com\/(?:pg\/)?([^\/?#]+)/i); if (!m || /^(share|profile\.php|groups|people)$/i.test(m[1])) throw new Error('حط رابط الصفحة نفسها (مثل facebook.com/اسم-الصفحة) أو رقمها');
  m = link.match(/-(\d{6,})\/?$/); if (m) return m[1];
  const u = link.match(/facebook\.com\/(?:pg\/)?([^\/?#]+)/i)[1];
  const j = batch_([encodeURIComponent(u) + '?fields=id'])[0]; if (!j || !j.id) throw new Error('ما كدرت أعرف رقم الصفحة من الرابط — حط رقم الصفحة (Page ID) بداله');
  return j.id;
}
function pageReqs_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_pages') || '[]'); } catch (e) { return []; } }
function pageRequest_(p, me) {
  const id = pageId_(p.link), L = pageReqs_();
  let name = ''; try { name = (batch_([id + '?fields=name'])[0] || {}).name || ''; } catch (e) {}
  write_([{ url: BM_ID + '/client_pages', body: { page_id: id, permitted_tasks: JSON.stringify(['MANAGE', 'CREATE_CONTENT', 'MODERATE', 'ADVERTISE', 'ANALYZE']) } }]);
  const rest = L.filter(x => x.id !== id);
  rest.unshift({ id: id, name: name || p.name || '', link: String(p.link || ''), at: new Date().toISOString(), by: me.name });
  PropertiesService.getScriptProperties().setProperty('pr_pages', JSON.stringify(rest.slice(0, 300)));
  return pagesList_();
}
function pagesList_() { // كل الطلبات ويا حالتها: وافق (الصفحة صارت بحساب الأعمال) أو ينتظر
  const L = pageReqs_(); if (!L.length) return [];
  const have = {}; ['client_pages', 'owned_pages'].forEach(e => { try { graphAll_(BM_ID + '/' + e, { fields: 'id', limit: 200 }).forEach(x => have[x.id] = 1); } catch (x) {} });
  assignNew_(L.filter(x => have[x.id]).map(x => x.id)); // الصفحات اللي طلبناها من البرنامج ووافق عليها العميل بس
  return L.map(x => Object.assign({}, x, { ok: !!have[x.id] }));
}
// مستخدم البرنامج qaf-promo لازم ياخذ صلاحية على الصفحة حتى يرفع إعلانات عليها
const PAGE_TASKS = JSON.stringify(['MANAGE', 'CREATE_CONTENT', 'MODERATE', 'ADVERTISE', 'ANALYZE']);
function sysUser_() { // رقم مستخدم البرنامج الخاص بالتطبيق (Meta ما تقبل الرقم العام)
  const P = PropertiesService.getScriptProperties(); let id = P.getProperty('pr_sysid'); if (id) return id;
  const r = batch_(['me?fields=id'])[0]; if (!r || !r.id) throw new Error('ما گدرت أعرف رقم مستخدم البرنامج');
  P.setProperty('pr_sysid', r.id); return r.id;
}
function ebUser_() { // ابتهال من موظفين حساب الأعمال (حتى تاخذ تحكم كامل بصفحات العملاء)
  const P = PropertiesService.getScriptProperties(); let id = P.getProperty('pr_ebuser'); if (id) return id;
  try { const L = graphAll_(BM_ID + '/business_users', { fields: 'id,name', limit: 200 }); const h = L.find(u => /ابتهال|ebtihal|ibtihal/i.test(norm_(u.name)) || /ابتهال/.test(String(u.name))); if (h) { P.setProperty('pr_ebuser', h.id); return h.id; } } catch (e) {}
  return '';
}
function assignNew_(ids) {
  const P = PropertiesService.getScriptProperties(); let done = {}; try { done = JSON.parse(P.getProperty('pr_assigned') || '{}'); } catch (e) {}
  const todo = ids.filter(id => !done[id]); if (!todo.length) return { ok: 0, bad: [] };
  let ok = 0; const bad = [];
  const eb = ebUser_();
  todo.forEach(id => { try { write_([{ url: id + '/assigned_users', body: { user: sysUser_(), tasks: PAGE_TASKS, business: BM_ID } }]); done[id] = 1; ok++; } catch (e) { bad.push(id + ': ' + e.message); }
    if (eb) { try { write_([{ url: id + '/assigned_users', body: { user: eb, tasks: PAGE_TASKS, business: BM_ID } }]); } catch (e) { bad.push(id + ' (ابتهال): ' + e.message); } } });
  if (!eb) bad.push('ما لكيت ابتهال بموظفين حساب الأعمال · ضيفها موظفة حتى تصعد أدمن على الصفحات');
  P.setProperty('pr_lastassign', JSON.stringify({ at: new Date().toISOString(), bad: bad.slice(0, 10) }));
  P.setProperty('pr_assigned', JSON.stringify(done)); CacheService.getScriptCache().removeAll(['pr_bmpages', 'pr_mypages']);
  return { ok: ok, bad: bad };
}
function assignPages() { // تشغيل يدوي: صلاحية إعلانات لمستخدم البرنامج على كل صفحات حساب الأعمال الحالية
  CacheService.getScriptCache().remove('pr_bmpages');
  const ids = []; ['client_pages', 'owned_pages'].forEach(e => { try { graphAll_(BM_ID + '/' + e, { fields: 'id', limit: 200 }).forEach(x => ids.push(x.id)); } catch (x) { Logger.log(e + ': ' + x.message); } });
  const r = assignNew_(ids); Logger.log('الصفحات: ' + ids.length + ' · انعطت صلاحية: ' + r.ok + ' · فشل: ' + r.bad.length); r.bad.slice(0, 8).forEach(x => Logger.log('✗ ' + x));
}
// ---- حسابات العملاء الإعلانية: طلب صلاحية، والعميل يوافق ----
function accReqs_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_accreqs') || '[]'); } catch (e) { return []; } }
function accRequest_(p, me) {
  const n = String(p.id || '').replace(/\D/g, ''); if (n.length < 6) throw new Error('رقم الحساب الإعلاني غلط');
  write_([{ url: BM_ID + '/client_ad_accounts', body: { adaccount_id: 'act_' + n, permitted_tasks: JSON.stringify(['MANAGE', 'ADVERTISE', 'ANALYZE']) } }]);
  const L = accReqs_().filter(x => x.id !== 'act_' + n);
  L.unshift({ id: 'act_' + n, name: String(p.name || '').trim(), at: new Date().toISOString(), by: me.name });
  PropertiesService.getScriptProperties().setProperty('pr_accreqs', JSON.stringify(L.slice(0, 300)));
  return accList_();
}
function accList_() {
  const L = accReqs_(); if (!L.length) return [];
  const have = {}; accounts_(true).forEach(a => have[a.id] = a.name);
  return L.map(x => Object.assign({}, x, { ok: !!have[x.id], metaName: have[x.id] || '' }));
}
// ---- روابط العملاء: الحساب الإعلاني (علامة Meta) ورابط الانستا، لكل عميل ----
function linksAll_() { try { return JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_links') || '{}'); } catch (e) { return {}; } }
function setLink_(p) {
  const key = String(p.key || '').slice(0, 120); if (!key) throw new Error('العميل غلط');
  const L = linksAll_(), o = L[key] || {};
  if (p.meta !== undefined) { if (p.meta) o.meta = okAcc_(p.meta); else delete o.meta; }
  if (p.ig !== undefined) {
    let u = String(p.ig || '').trim();
    if (u && !/^https?:\/\//.test(u)) u = 'https://www.instagram.com/' + u.replace(/^@/, '').replace(/\/+$/, '') + '/';
    if (u && !/^https:\/\/(www\.)?instagram\.com\/[A-Za-z0-9._]+/.test(u)) throw new Error('رابط الانستا غلط');
    if (u) o.ig = u.split('?')[0]; else delete o.ig;
  }
  if (Object.keys(o).length) L[key] = o; else delete L[key];
  PropertiesService.getScriptProperties().setProperty('pr_links', JSON.stringify(L)); CacheService.getScriptCache().remove('pr_ends');
  return L;
}
// ---- اقتراحات الحذف: العملاء اللي اشتراكهم ينتهي اليوم (من شيت المتابعة، قراءة بس) ----
const FOLLOW_FALLBACK = '183bhEBNORFWyiX4NQsHvYtjth34GhjeXvp0TbqVBo3c', END_TXT = 'انتهاء اشتراك';
function followIdNow_() {
  const now = Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy-MM'), sh = SpreadsheetApp.openById(USERS_FILE).getSheetByName('الإعدادات'); const o = {};
  if (sh && sh.getLastRow() > 0) sh.getRange(1, 1, sh.getLastRow(), 2).getDisplayValues().forEach(r => { if (r[0]) o[r[0].trim()] = r[1].trim(); });
  const keys = Object.keys(o).filter(k => /^follow:\d{4}-\d{2}$/.test(k) && k.slice(7) <= now).sort();
  return keys.length ? o[keys[keys.length - 1]] : FOLLOW_FALLBACK;
}
const norm_ = (t) => String(t || '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/[\s\u064B-\u065F_\-–.·]/g, '').toLowerCase();
function endsToday_(force) { // يقرا شيت المتابعة مباشرة كل مرة (بلا خزن)
  const sh = SpreadsheetApp.openById(followIdNow_()).getSheetByName('متابعة'); if (!sh) return [];
  const top = sh.getRange(1, 1, Math.min(8, Math.max(1, sh.getLastRow())), Math.min(10, sh.getMaxColumns())).getDisplayValues();
  let h = top.findIndex(r => String(r[0]).trim() === 'اسم الشركة'); if (h < 0) h = 3;
  let di = (top[h] || []).findIndex(x => /^\d{1,2}\s*-\s*\d{1,2}$/.test(String(x).trim())); if (di < 0) di = 8;
  const first = h + 2, last = sh.getLastRow(), cols = di + 1 + 31; if (last < first) return [];
  const d = Number(Utilities.formatDate(new Date(), 'Asia/Baghdad', 'd')), m = Number(Utilities.formatDate(new Date(), 'Asia/Baghdad', 'M'));
  const v = sh.getRange(first, 1, last - first + 1, Math.min(cols, sh.getMaxColumns())).getDisplayValues(), bg = sh.getRange(first, 1, last - first + 1, Math.min(6, sh.getMaxColumns())).getBackgrounds();
  // أي درجة أحمر: الغامق (مثل #990000 و#cc0000) والفاتح (مثل #f4cccc و#fce8e6)
  const red = (h) => { const m = String(h || '').match(/^#([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i); if (!m) return false; const r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
    const dark = r >= 0x50 && g <= 0x70 && b <= 0x70 && r - Math.max(g, b) >= 0x40;
    const light = r >= 0xc0 && r - g >= 20 && r - b >= 20 && Math.abs(g - b) <= 40;
    return dark || light; };
  const accs = accounts_(false).map(a => ({ id: a.id, name: a.name, n: norm_(a.name) })), out = [];
  const L = linksAll_(); // الحساب اللي اختاره المدير يدوياً للعميل يتقدّم على التطابق بالاسم
  // نفس السطر الأحمر بواجهة الشركة: لون أحمر بالشيت، أو «تم تسليم الحساب»، أو «انتهاء اشتراك» وصل يومه وما تجدد بعده
  const sm = Number((String((top[h] || [])[di] || '').match(/^(\d{1,2})\s*-/) || [])[1] || m), upto = sm === m ? d : 31;
  const notes = (x) => String(x || '').split(/\s*\\\s*/).map(t => t.trim()).filter(Boolean);
  const appRed = (r) => { const days = []; for (let k = 0; k < 31; k++) days.push(String(r[di + k] || ''));
    if (days.some(x => x.includes('تم تسليم الحساب'))) return true;
    let lr = 0; days.forEach((x, k) => { if (notes(x).some(t => t.startsWith('تجديد اشتراك'))) lr = k + 1; });
    return days.some((x, k) => k + 1 <= upto && k + 1 > lr && notes(x).includes(END_TXT)); };
  v.forEach((r, i) => {
    if (!String(r[0]).trim() && !String(r[2]).trim()) return;
    if (!bg[i].some(red) && !appRed(r)) return; // العميل الأحمر بالمتابعة = انتهى اشتراكه
    const co = String(r[0]).trim(), cl = String(r[2]).trim(), nc = norm_(co), nl = norm_(cl);
    const ok = (x) => x.length >= 3, hit2 = accs.find(a => ok(a.n) && ((ok(nc) && (a.n.includes(nc) || nc.includes(a.n))) || (ok(nl) && (a.n.includes(nl) || nl.includes(a.n)))));
    const man = L['co:' + nc] && L['co:' + nc].meta, a2 = man ? accs.find(a => a.id === man) : hit2;
    out.push({ co: co || cl, cl: cl, key: 'co:' + nc, acc: a2 ? a2.id : '', accName: a2 ? a2.name : '', manual: !!man });
  });
  return out;
}
// ---- انستا العملاء: العميل يشاركه كشريك (Meta ما تسمح بطلب من البرنامج)، والبرنامج يربطه بالحساب الإعلاني ----
function igList_() {
  const out = {}, add = (x, own) => { const id = String(x.id); if (!out[id]) out[id] = { id: id, user: x.username || '', pic: x.profile_pic || x.profile_picture_url || '', own: own }; };
  [['client_instagram_assets', false], ['owned_instagram_assets', true], ['instagram_accounts', true]].forEach(([e, own]) => { try { graphAll_(BM_ID + '/' + e, { fields: 'id,username,profile_pic', limit: 100 }).forEach(x => add(x, own)); } catch (x) {} });
  const L = Object.keys(out).map(k => out[k]);
  if (L.length) { try { batchMany_(L.map(x => x.id + '/authorized_adaccounts?business=' + BM_ID + '&fields=id,name&limit=50')).forEach((b, k) => { L[k].accs = ((b && b.data) || []).map(a => ({ id: a.id, name: a.name })); }); } catch (e) {} }
  return L;
}
function igLink_(ig, acc) {
  ig = String(ig || ''); if (!/^\d+$/.test(ig)) throw new Error('رقم الانستا غلط'); acc = okAcc_(acc);
  write_([{ url: ig + '/authorized_adaccounts', body: { business: BM_ID, account_id: acc.replace(/^act_/, '') } }]);
  return igList_();
}
// ---- ربط حساب ابتهال (أدمن على صفحات العملاء): تسجيل دخول مرة وحدة، والمفتاح ينحفظ هنا بس ----
const APP_ID = '1842543203552256';
const EB_SCOPES = 'pages_show_list,pages_read_engagement,pages_manage_ads,pages_manage_metadata,ads_management,business_management,instagram_basic';
function ebTok_() { return PropertiesService.getScriptProperties().getProperty('EB_TOKEN') || ''; }
function ebStatus_() { const P = PropertiesService.getScriptProperties(); return { linked: !!ebTok_(), name: P.getProperty('EB_NAME') || '', at: P.getProperty('EB_AT') || '', exp: P.getProperty('EB_EXP') || '', appSecret: !!P.getProperty('APP_SECRET'), appId: APP_ID, scopes: EB_SCOPES }; }
function ebLink_(code, redirect) {
  const P = PropertiesService.getScriptProperties(), sec = P.getProperty('APP_SECRET');
  if (!sec) throw new Error('ناقص APP_SECRET بإعدادات الخادم');
  const q = (o) => Object.keys(o).map(k => k + '=' + encodeURIComponent(o[k])).join('&');
  let r = UrlFetchApp.fetch('https://graph.facebook.com/' + VER + 'oauth/access_token?' + q({ client_id: APP_ID, client_secret: sec, redirect_uri: redirect, code: code }), { muteHttpExceptions: true });
  let j = JSON.parse(r.getContentText() || '{}'); if (!j.access_token) throw new Error('Meta: ' + ((j.error && j.error.message) || 'ما انربط'));
  r = UrlFetchApp.fetch('https://graph.facebook.com/' + VER + 'oauth/access_token?' + q({ grant_type: 'fb_exchange_token', client_id: APP_ID, client_secret: sec, fb_exchange_token: j.access_token }), { muteHttpExceptions: true });
  const k = JSON.parse(r.getContentText() || '{}'), tok = k.access_token || j.access_token;
  const me = JSON.parse(UrlFetchApp.fetch('https://graph.facebook.com/' + VER + 'me?fields=name&access_token=' + encodeURIComponent(tok), { muteHttpExceptions: true }).getContentText() || '{}');
  P.setProperties({ EB_TOKEN: tok, EB_NAME: me.name || '', EB_AT: new Date().toISOString(), EB_EXP: k.expires_in ? new Date(Date.now() + k.expires_in * 1000).toISOString() : '' });
  CacheService.getScriptCache().remove('pr_ebpages');
  return ebStatus_();
}
function ebPages_() { // صفحات ابتهال ويا انستاتها
  const t = ebTok_(); if (!t) return [];
  const c = CacheService.getScriptCache(), h = c.get('pr_ebpages'); if (h) return JSON.parse(h);
  let out = [], url = 'me/accounts?fields=id,name,instagram_business_account{id,username}&limit=100';
  for (let i = 0; i < 10 && url; i++) {
    const j = batch_([url], t)[0] || {}; (j.data || []).forEach(x => out.push({ id: x.id, name: x.name, ig: x.instagram_business_account ? x.instagram_business_account.id : '', igUser: x.instagram_business_account ? x.instagram_business_account.username : '' }));
    url = j.paging && j.paging.cursors && j.paging.next ? 'me/accounts?fields=id,name,instagram_business_account{id,username}&limit=100&after=' + j.paging.cursors.after : '';
  }
  try { c.put('pr_ebpages', JSON.stringify(out), 600); } catch (e) {}
  return out;
}

// ---- رفع حملة جديدة: تنرفع شغالة مباشرة ----
// تجهيز: يلگى الحساب الإعلاني، صفحاته وانستاه، والمنشور من الرابط (أو آخر المنشورات حتى تختار)
function findByName_(list, name) { const n = norm_(name); if (n.length < 2) return null; return list.find(x => norm_(x.name) === n) || list.find(x => { const m = norm_(x.name); return m.length >= 3 && (m.includes(n) || n.includes(m)); }) || null; }
function pageTok_(pid) { // مفتاح الصفحة (من صلاحية مستخدم البرنامج عليها)
  const c = CacheService.getScriptCache(), k = 'pr_ptok_' + pid, h = c.get(k); if (h) return h;
  const r = batch_([pid + '?fields=access_token'])[0]; const t = (r && r.access_token) || '';
  if (t) try { c.put(k, t, 3000); } catch (e) {} return t;
}
function resolveLink_(link) { // روابط share/… تتحول للرابط الحقيقي
  let u = String(link || '').trim();
  for (let i = 0; i < 4 && /facebook\.com\/share\/|fb\.watch|fb\.me/.test(u); i++) {
    try { const r = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } }); const h = r.getAllHeaders(), loc = h.Location || h.location; if (!loc) break; u = String(Array.isArray(loc) ? loc[0] : loc); } catch (e) { break; }
    const nx = (u.match(/[?&]next=([^&]+)/) || [])[1]; if (nx) u = decodeURIComponent(nx);
  }
  return u;
}
function idsIn_(t) { // الأرقام اللي ممكن تكون رقم المنشور أو الفيديو بالرابط
  const out = []; String(t || '').replace(/(?:reel|reels|videos|posts|story_fbid=|fbid=|v=|permalink\/)\/?(\d{8,})/g, (m, d) => { out.push(d); return m; }); return out;
}
function myPages_() { // الصفحات اللي مستخدم البرنامج عنده صلاحية عليها
  const c = CacheService.getScriptCache(), h = c.get('pr_mypages'); if (h) return JSON.parse(h);
  const out = []; try { graphAll_('me/accounts', { fields: 'id,name,instagram_business_account{id,username}', limit: 100 }).forEach(x => out.push({ id: x.id, name: x.name, ig: x.instagram_business_account ? x.instagram_business_account.id : '', igUser: x.instagram_business_account ? x.instagram_business_account.username : '' })); } catch (e) {}
  out.sort((a, b) => String(a.name).localeCompare(String(b.name), 'ar'));
  try { c.put('pr_mypages', JSON.stringify(out), 300); } catch (e) {}
  return out;
}
function prepLaunch_(p) {
  let acc = String(p.acc || '');
  if (!acc && p.accName) { const a = findByName_(accounts_(false), p.accName); if (!a) throw new Error('ما لكيت حساب إعلاني باسم «' + p.accName + '»'); acc = a.id; }
  acc = okAcc_(acc); const link = String(p.link || '').trim();
  const r = batch_([acc + '/promote_pages?fields=id,name,instagram_business_account{id,username}&limit=10', acc + '/instagram_accounts?fields=id,username&limit=10']);
  let pages = ((r[0] || {}).data || []).map(x => ({ id: x.id, name: x.name, ig: x.instagram_business_account ? x.instagram_business_account.id : '', igUser: x.instagram_business_account ? x.instagram_business_account.username : '' }));
  let via = '', tok = ''; const all = myPages_();
  // كل الصفحات اللي البرنامج عنده صلاحية عليها (حتى نختار منها بالقائمة)
  pages.forEach(x => { if (!all.find(a => a.id === x.id)) all.push(x); });
  if (p.pageId) { const hit = all.find(x => x.id === String(p.pageId)); if (!hit) throw new Error('البرنامج ما عنده صلاحية على هاي الصفحة'); pages = [hit]; }
  else if (p.pageName) { const hit = findByName_(all, p.pageName); if (!hit) throw new Error('ما لكيت صفحة باسم «' + p.pageName + '» · اختارها من القائمة'); pages = [hit]; }
  else if (!pages.length && p.accName) { const hit = findByName_(all, p.accName); if (hit) pages = [hit]; }
  const igs = {}; pages.forEach(x => { if (x.ig) igs[x.ig] = x.igUser; }); ((r[1] || {}).data || []).forEach(x => { igs[x.id] = x.username || igs[x.id] || ''; });
  const isIg = /instagram\.com/i.test(link), out = { acc: acc, accName: (accounts_(false).find(a => a.id === acc) || {}).name || '', via: via, pages: pages, allPages: all.map(x => ({ id: x.id, name: x.name })), igs: Object.keys(igs).map(k => ({ id: k, user: igs[k] })), post: null, posts: [] };
  if (isIg) {
    const code = (link.match(/instagram\.com\/(?:[^\/]+\/)?(?:p|reel|tv)\/([A-Za-z0-9_-]+)/) || [])[1] || '';
    const ids = Object.keys(igs);
    if (!ids.length) throw new Error('ما لكيت حساب انستغرام مربوط بهاي الصفحة أو بالحساب الإعلاني · لازم الانستا يكون مربوط بالصفحة أو مضاف كشريك لحساب الأعمال');
    const errs = [];
    batchErr_(ids.map(id => id + '/media?fields=id,permalink,media_type,media_url,thumbnail_url,caption,timestamp&limit=25'), tok).forEach((res, k) => {
      if (!res.ok) { errs.push('@' + (igs[ids[k]] || ids[k]) + ': ' + res.err); return; } const b = res.data;
      ((b && b.data) || []).forEach(m => { const it = { via: via, type: 'ig', id: m.id, ig: ids[k], page: (pages.find(x => x.ig === ids[k]) || pages[0] || {}).id || '', pic: m.thumbnail_url || m.media_url || '', text: (m.caption || '').slice(0, 90), link: m.permalink, at: m.timestamp };
        out.posts.push(it); if (code && m.permalink && m.permalink.includes('/' + code)) out.post = it; });
    });
    if (!out.posts.length && errs.length) throw new Error('ما گدرت أقرا منشورات الانستا · ' + errs.join(' | '));
    out.igNote = 'حسابات الانستا: ' + ids.map(id => '@' + (igs[id] || id)).join('، ') + (code && !out.post ? ' · المنشور من الرابط مو موجود بآخر 25 منشور' : '');
  } else {
    const pg = pages.map(x => x.id); if (!pg.length) return out;
    const real = link ? resolveLink_(link) : '', ids = idsIn_(real + ' ' + link), errs = [];
    pg.forEach(pid => {
      const ptok = pageTok_(pid) || tok; // منشورات الصفحة تحتاج مفتاح الصفحة نفسها
      const res = batchErr_([pid + '/posts?fields=id,permalink_url,full_picture,message,created_time,attachments{target{id},url}&limit=30', pid + '/video_reels?fields=id,post_id,permalink_url,picture,description,created_time&limit=15'], ptok);
      if (!res[0].ok) errs.push(res[0].err);
      const seen = {};
      const add = (m, isReel) => {
        const pidPost = isReel ? (m.post_id ? (String(m.post_id).includes('_') ? m.post_id : pid + '_' + m.post_id) : '') : m.id; if (!pidPost || seen[pidPost]) return; seen[pidPost] = 1;
        const pl = String(m.permalink_url || ''), full = /^https?:/.test(pl) ? pl : 'https://www.facebook.com' + pl;
        const it = { via: via, type: 'fb', id: pidPost, page: pid, pic: m.full_picture || m.picture || '', text: ((isReel ? '🎬 ' : '') + (m.message || m.description || '')).slice(0, 90), link: full, at: m.created_time };
        out.posts.push(it);
        const mine = [pidPost.split('_')[1] || '', isReel ? m.id : ''].concat(((m.attachments || {}).data || []).map(a => (a.target || {}).id || '')).filter(Boolean);
        if (ids.length && mine.some(x => ids.indexOf(String(x)) >= 0)) out.post = it;
        else if (real && full.split('?')[0].replace(/\/$/, '') === real.split('?')[0].replace(/\/$/, '')) out.post = it;
      };
      ((res[0].ok && res[0].data.data) || []).forEach(m => add(m, false));
      ((res[1].ok && res[1].data.data) || []).forEach(m => add(m, true));
    });
    if (!out.posts.length && errs.length) throw new Error('ما گدرت أقرا منشورات الصفحة · ' + errs[0]);
    if (link && !out.post) out.igNote = 'المنشور من الرابط مو بآخر منشورات الصفحة' + (real && real !== link ? ' (الرابط يودي لـ ' + real.slice(0, 80) + ')' : '');
  }
  out.posts.sort((a, b) => String(b.at).localeCompare(String(a.at))); out.posts = out.posts.slice(0, 12);
  return out;
}
function geo_(text) { // «العراق» أو أسماء مدن/محافظات
  const t = String(text || '').trim(); if (!t || /^العراق$/.test(t)) return { countries: ['IQ'] };
  const parts = t.split(/[،,]|\s+و\s*/).map(x => x.replace(/^محافظة\s*/, '').trim()).filter(Boolean), cities = [], regions = [], miss = [];
  parts.forEach(q => {
    if (q === 'العراق') return;
    const j = batch_(['search?type=adgeolocation&location_types=' + encodeURIComponent('["region","city"]') + '&country_code=IQ&locale=ar_AR&q=' + encodeURIComponent(q)])[0] || {};
    const hit = (j.data || [])[0]; if (!hit) { miss.push(q); return; }
    if (hit.type === 'region') regions.push({ key: hit.key }); else cities.push({ key: hit.key, radius: 25, distance_unit: 'kilometer' });
  });
  if (!cities.length && !regions.length) return { countries: ['IQ'], miss: miss };
  const g = {}; if (cities.length) g.cities = cities; if (regions.length) g.regions = regions; if (miss.length) g.miss = miss; return g;
}
function interests_(text) {
  const out = [], miss = [];
  String(text || '').split(/[،,+]|\s+و\s*/).map(x => x.trim()).filter(Boolean).slice(0, 6).forEach(q => {
    const j = batch_(['search?type=adinterest&locale=ar_AR&limit=1&q=' + encodeURIComponent(q)])[0] || {}; const h = (j.data || [])[0];
    if (h) out.push({ id: h.id, name: h.name }); else miss.push(q);
  });
  return { list: out, miss: miss };
}
function launch_(p, me) {
  const acc = okAcc_(p.acc), post = p.post || {}, tok = post.via === 'eb' ? ebTok_() : ''; days = Math.max(1, Math.min(60, Number(p.days) || 0)), amount = Number(p.amount) || 0;
  if (!/^\d+(_\d+)?$/.test(String(post.id || ''))) throw new Error('اختار المنشور');
  if (!(amount >= 1)) throw new Error('المبلغ غلط');
  const page = String(post.page || ''); if (!/^\d+$/.test(page)) throw new Error('ما لكيت صفحة العميل');
  const g = geo_(p.region), it = interests_(p.interests), miss = (g.miss || []).concat(it.miss);
  delete g.miss;
  const tz = 'Asia/Baghdad', start = new Date(Date.now() + 10 * 60000), end = new Date(start.getTime() + days * 864e5);
  const iso = (d) => Utilities.formatDate(d, tz, "yyyy-MM-dd'T'HH:mm:ssZ"), day = Utilities.formatDate(new Date(), tz, 'd/M');
  const client = String(p.client || '').trim() || 'عميل';
  const name = 'شركة قاف · ' + client + ' · ' + day;
  const OBJ = { msg: ['OUTCOME_ENGAGEMENT', 'CONVERSATIONS', 'MESSENGER'], eng: ['OUTCOME_ENGAGEMENT', 'POST_ENGAGEMENT', 'ON_POST'], reach: ['OUTCOME_AWARENESS', 'REACH', ''] }[p.obj] || ['OUTCOME_ENGAGEMENT', 'POST_ENGAGEMENT', 'ON_POST'];
  if (post.type === 'ig' && OBJ[2] === 'MESSENGER') OBJ[2] = 'INSTAGRAM_DIRECT';
  const tg = { geo_locations: g, age_min: Math.max(18, Number(p.ageMin) || 18), age_max: Math.min(65, Number(p.ageMax) || 65) };
  if (p.gender === 'm') tg.genders = [1]; else if (p.gender === 'f') tg.genders = [2];
  if (it.list.length) tg.flexible_spec = [{ interests: it.list }];
  if (post.type === 'ig') { tg.publisher_platforms = ['instagram']; }
  let camp; try { camp = write_([{ url: acc + '/campaigns', body: { name: name, objective: OBJ[0], status: 'ACTIVE', special_ad_categories: '[]', is_adset_budget_sharing_enabled: 'false' } }], tok)[0]; } catch (e) { throw new Error('خطوة الحملة · ' + e.message); }
  const setB = { name: name + ' · مجموعة', campaign_id: camp.id, status: 'ACTIVE', lifetime_budget: Math.round(amount * 100), start_time: iso(start), end_time: iso(end),
    billing_event: 'IMPRESSIONS', optimization_goal: OBJ[1], bid_strategy: 'LOWEST_COST_WITHOUT_CAP', targeting: JSON.stringify(tg), promoted_object: JSON.stringify({ page_id: page }) };
  if (OBJ[2]) setB.destination_type = OBJ[2];
  let set;
  try { set = write_([{ url: acc + '/adsets', body: setB }], tok)[0]; }
  catch (e) { try { write_([{ method: 'DELETE', url: camp.id }], tok); } catch (x) {} throw new Error('خطوة المجموعة الإعلانية · ' + e.message); }
  const cr = post.type === 'ig' ? { name: name + ' · تصميم', object_id: page, instagram_user_id: String(post.ig || ''), source_instagram_media_id: String(post.id) } : { name: name + ' · تصميم', object_story_id: String(post.id) };
  try {
    let crt; try { crt = write_([{ url: acc + '/adcreatives', body: cr }], tok)[0]; } catch (e) { throw new Error('خطوة تصميم الإعلان · ' + e.message); }
    write_([{ url: acc + '/ads', body: { name: name + ' · إعلان', adset_id: set.id, creative: JSON.stringify({ creative_id: crt.id }), status: 'ACTIVE' } }], tok);
  } catch (e) { try { write_([{ method: 'DELETE', url: camp.id }], tok); } catch (x) {} throw e; }
  if (p.staff || !me.boss) { try { assign_(camp.id, me.boss ? p.staff : me.name, me); } catch (e) {} }
  forget_();
  return { id: camp.id, name: name, miss: miss, url: 'https://adsmanager.facebook.com/adsmanager/manage/campaigns?act=' + acc.replace(/^act_/, '') + '&business_id=' + BM_ID + '&selected_campaign_ids=' + camp.id };
}
function forget_() { const c = CacheService.getScriptCache(); c.remove('pr_camps'); c.remove('pr_accs'); }
// تعديل حملة: الميزانية، تاريخ النهاية، تشغيل/إيقاف
function edit_(p) {
  const id = String(p.id || ''); if (!/^\d+$/.test(id)) throw new Error('رقم الحملة غلط');
  const cp = batch_([id + '?fields=daily_budget,lifetime_budget,stop_time,adsets.limit(25){id,end_time,effective_status,daily_budget,lifetime_budget}'])[0];
  if (!cp) throw new Error('ما لكيت الحملة بـ Meta');
  const now = Date.now(), sets = ((cp.adsets && cp.adsets.data) || []).filter(z => live_(z, now) || z.effective_status === 'PAUSED'), ops = [];
  if (p.budget != null && p.budget !== '') {
    const cents = Math.round(Number(p.budget) * 100); if (!(cents > 0)) throw new Error('الميزانية غلط');
    if (cp.daily_budget) ops.push({ url: id, body: { daily_budget: cents } });
    else if (cp.lifetime_budget) ops.push({ url: id, body: { lifetime_budget: cents } });
    else if (sets.length === 1) ops.push({ url: sets[0].id, body: sets[0].daily_budget ? { daily_budget: cents } : { lifetime_budget: cents } });
    else throw new Error('الحملة بيها أكثر من مجموعة إعلانية بميزانيات منفصلة — عدّل الميزانية من مدير الإعلانات');
  }
  if (p.end) {
    const t = new Date(p.end + 'T23:59:00+03:00'); if (isNaN(t) || t.getTime() < now) throw new Error('تاريخ النهاية لازم يكون بعد هسة');
    const iso = Utilities.formatDate(t, 'Asia/Baghdad', "yyyy-MM-dd'T'HH:mm:ssZ");
    sets.forEach(z => ops.push({ url: z.id, body: { end_time: iso } }));
    if (cp.stop_time) ops.push({ url: id, body: { stop_time: iso } });
  }
  if (p.status === 'ACTIVE' || p.status === 'PAUSED') ops.push({ url: id, body: { status: p.status } });
  if (!ops.length) throw new Error('ماكو شي تغيّر');
  write_(ops); forget_(); return true;
}
// حذف عميل: يطلّع حسابه الإعلاني من حساب أعمال شركة قاف، ويرجّع صفحاته حتى تطلع منها بنفسك
// ---- حذف عميل: خطوات منفصلة حتى الواجهة تبين كل خطوة ----
function okAcc_(acc) { acc = String(acc || ''); if (!/^act_\d+$/.test(acc)) throw new Error('رقم الحساب غلط'); if (!accounts_(false).some(a => a.id === acc)) throw new Error('الحساب مو موجود بحساب أعمال شركة قاف'); return acc; }
function clientInfo_(acc) { // الحملات النشطة وعدد الجماهير المحفوظة (للتنبيه بس — البرنامج ما يحذف الجماهير)
  acc = okAcc_(acc);
  const r = batch_([acc + '/campaigns?effective_status=' + encodeURIComponent('["ACTIVE"]') + '&fields=id,name&limit=100', acc + '/customaudiences?fields=id,name&limit=200', acc + '/promote_pages?fields=id,name&limit=10']);
  return { active: ((r[0] || {}).data || []).length, audiences: ((r[1] || {}).data || []).map(x => x.name), pages: ((r[2] || {}).data || []).map(x => ({ id: x.id, name: x.name })) };
}
function bmPages_() { // صفحات حساب الأعمال (للبحث بالاسم)
  const c = CacheService.getScriptCache(), h = c.get('pr_bmpages'); if (h) return JSON.parse(h);
  const out = []; ['client_pages', 'owned_pages'].forEach(e => { try { graphAll_(BM_ID + '/' + e, { fields: 'id,name', limit: 200 }).forEach(x => out.push({ id: x.id, name: x.name, own: e === 'owned_pages' })); } catch (x) {} });
  try { c.put('pr_bmpages', JSON.stringify(out), 600); } catch (e) {}
  return out;
}
function findPage_(q) {
  const n = norm_(q); if (n.length < 2) throw new Error('اكتب اسم الصفحة');
  return bmPages_().filter(x => !x.own && norm_(x.name).includes(n)).slice(0, 8).map(x => ({ id: x.id, name: x.name, pic: 'https://graph.facebook.com/' + x.id + '/picture?type=square' }));
}
function rmStep_(p) {
  const acc = okAcc_(p.acc);
  if (p.step === 'pause') {
    const ids = ((batch_([acc + '/campaigns?effective_status=' + encodeURIComponent('["ACTIVE"]') + '&fields=id&limit=100'])[0] || {}).data || []).map(x => x.id);
    for (let i = 0; i < ids.length; i += 50) write_(ids.slice(i, i + 50).map(id => ({ url: id, body: { status: 'PAUSED' } })));
    forget_(); return { n: ids.length };
  }
  if (p.step === 'acc') { write_([{ method: 'DELETE', url: BM_ID + '/client_ad_accounts', body: { adaccount_id: acc } }]); forget_(); return { ok: 1 }; }
  if (p.step === 'page') {
    const id = String(p.page || ''); if (!/^\d+$/.test(id)) throw new Error('رقم الصفحة غلط');
    if (!bmPages_().some(x => x.id === id && !x.own)) throw new Error('الصفحة مو موجودة كصفحة عميل بحساب الأعمال');
    write_([{ method: 'DELETE', url: BM_ID + '/client_pages', body: { page_id: id } }]); CacheService.getScriptCache().remove('pr_bmpages'); return { ok: 1 };
  }
  throw new Error('خطوة غير معروفة');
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
  const accs = accounts_(false), out = [], st = encodeURIComponent(JSON.stringify(LIVE.concat(['PAUSED'])));
  const cf = 'id,name,effective_status,updated_time,objective,daily_budget,lifetime_budget,start_time,stop_time,adsets.limit(25){end_time,effective_status,daily_budget,lifetime_budget},ads.limit(1){creative{thumbnail_url,image_url}}', now = Date.now();
  {
    batchMany_(accs.map(a => a.id + '/campaigns?limit=100&effective_status=' + st + '&fields=' + cf)).forEach((b, k) => {
      const a = accs[k];
      // الحملة تنحسب شغالة إذا مو خالصة: وقتها ما انتهى، وبيها مجموعة إعلانية وقتها ما انتهى
      // (Meta تخلي الحملة «ACTIVE» حتى بعد ما تخلص مجموعاتها، فلازم نفحص التواريخ)
      ((b && b.data) || []).filter(cp => {
        if (cp.stop_time && Date.parse(cp.stop_time) < now) return false;
        // الموقوفة يدوياً: تطلع إذا انوقفت خلال آخر 14 يوم ووقتها ما خلص (حتى ترجع تشغلها من البرنامج)
        if (cp.effective_status === 'PAUSED' && !(Date.parse(cp.updated_time) > now - 14 * 864e5)) return false;
        const sets = (cp.adsets && cp.adsets.data) || [];
        if (!sets.length) return cp.effective_status !== 'ACTIVE';
        return sets.some(z => live_(z, now));
      }).forEach(cp => out.push({ acc: a.id, accName: a.name, accStatus: a.account_status, disable: a.disable_reason, cur: a.currency, bal: a.balance ? Number(a.balance) / 100 : 0, id: cp.id, name: cp.name, st: cp.effective_status, obj: cp.objective,
        daily: cp.daily_budget ? Number(cp.daily_budget) / 100 : sumB_(cp, 'daily_budget', now), life: cp.lifetime_budget ? Number(cp.lifetime_budget) / 100 : sumB_(cp, 'lifetime_budget', now), start: cp.start_time, stop: cp.stop_time || ends_(cp), img: img_(cp) }));
    });
  }
  const res = { at: new Date().toISOString(), accounts: accs.length, camps: out };
  try { c.put('pr_camps', JSON.stringify(res), 120); } catch (e) {}
  return res;
}
function live_(z, now) { return (!z.end_time || Date.parse(z.end_time) > now) && LIVE.concat(['CAMPAIGN_PAUSED']).indexOf(z.effective_status) >= 0; }
function sumB_(cp, k, now) { // ميزانية المجموعات الشغالة إذا الميزانية مو على مستوى الحملة
  return ((cp.adsets && cp.adsets.data) || []).filter(z => live_(z, now)).reduce((t, z) => t + (z[k] ? Number(z[k]) / 100 : 0), 0);
}
function img_(cp) { const a = cp.ads && cp.ads.data && cp.ads.data[0], cr = a && a.creative; return cr ? (cr.thumbnail_url || cr.image_url || '') : ''; }
function ends_(cp) { // نهاية الحملة = آخر نهاية لمجموعاتها
  const e = ((cp.adsets && cp.adsets.data) || []).map(a => a.end_time).filter(Boolean).sort(); return e.length ? e[e.length - 1] : undefined;
}
// نخلي بس أنواع النتائج اللي تنعرض (حتى يبقى الحجم صغير)
const KEEP = ['onsite_conversion.messaging_conversation_started_7d', 'lead', 'link_click', 'post_engagement', 'video_view', 'like'];
function keep_(a) { return (a || []).filter(x => KEEP.indexOf(x.action_type) >= 0); }
// الأرقام من بداية الحملة لمجموعة حملات (لحد 50): {رقم الحملة: {spend, reach, actions, cost_per_action_type}}
// الواجهة تطلبها على دفعات سوية، فالأرقام تبين تدريجياً. كل حملة تنحفظ 5 دقايق.
function insights_(ids, force) {
  ids = (ids || []).map(String).filter(x => /^\d+$/.test(x)).slice(0, 50);
  const c = CacheService.getScriptCache(), map = {}, miss = [];
  const got = force ? {} : c.getAll(ids.map(id => 'ins_' + id));
  ids.forEach(id => { const h = got['ins_' + id]; if (h) map[id] = JSON.parse(h); else miss.push(id); });
  if (miss.length) {
    const put = {};
    batch_(miss.map(id => id + '/insights?date_preset=maximum&fields=spend,reach,actions,cost_per_action_type')).forEach((b, k) => {
      const d = b && b.data && b.data[0], v = d ? { spend: d.spend, reach: d.reach, actions: keep_(d.actions), cost_per_action_type: keep_(d.cost_per_action_type) } : {};
      map[miss[k]] = v; put['ins_' + miss[k]] = JSON.stringify(v);
    });
    try { c.putAll(put, 300); } catch (e) {}
  }
  return map;
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), me = who_(req.pin);
    if (!me) return out_({ ok: false, error: 'الرمز غلط أو هذا القسم للمدير بس' });
    if (req.action === 'login') return out_({ ok: true, name: me.name, boss: me.boss, staff: me.staff, linked: !!token_() });
    if (!token_()) return out_({ ok: false, error: 'البرنامج بعده ما مربوط بـ Meta' });
    if (req.action === 'campaigns') { const d = campaigns_(!!req.force), m = assigns_(); d.camps.forEach(x => x.staff = m[x.id] || ''); return out_({ ok: true, data: d }); }
    if (req.action === 'insights') return out_({ ok: true, ins: insights_(req.ids, !!req.force) });
    if (req.action === 'edit') return out_({ ok: true, done: edit_(req) });
    if (req.action === 'delCamp') { const id = String(req.id || ''); if (!/^\d+$/.test(id)) throw new Error('رقم الحملة غلط'); write_([{ method: 'DELETE', url: id }]); forget_(); return out_({ ok: true }); }
    if (req.action === 'clientInfo') return out_({ ok: true, info: clientInfo_(req.acc) });
    if (req.action === 'findPage') return out_({ ok: true, pages: findPage_(req.q) });
    if (req.action === 'rmStep') return out_({ ok: true, res: rmStep_(req) });
    if (req.action === 'img') return out_({ ok: true, data: imgData_(req.url) });
    if (req.action === 'ends') return out_({ ok: true, ends: endsToday_(!!req.force) });
    if (req.action === 'igList') return out_({ ok: true, ig: igList_(), accounts: accounts_(false).map(a => ({ id: a.id, name: a.name })) });
    if (req.action === 'igLink') return out_({ ok: true, ig: igLink_(req.ig, req.acc) });
    if (req.action === 'ebStatus') return out_({ ok: true, eb: ebStatus_() });
    if (req.action === 'ebLink') return out_({ ok: true, eb: ebLink_(req.code, req.redirect) });
    if (req.action === 'prepLaunch') return out_({ ok: true, res: prepLaunch_(req) });
    if (req.action === 'launch') return out_({ ok: true, res: launch_(req, me) });
    if (req.action === 'links') return out_({ ok: true, links: linksAll_() });
    if (req.action === 'followLinks') return out_({ ok: true, links: linksAll_(), accounts: accounts_(false).map(x => ({ id: x.id, name: x.name })) });
    if (req.action === 'setLink') return out_({ ok: true, links: setLink_(req) });
    if (req.action === 'accReqs') return out_({ ok: true, list: accList_() });
    if (req.action === 'accReq') return out_({ ok: true, list: accRequest_(req, me) });
    if (req.action === 'pages') { const pg = pagesList_(); let n = ''; try { const la = JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_lastassign') || '{}'); n = (la.bad || []).join(' · '); } catch (e) {} return out_({ ok: true, pages: pg, note: n }); }
    if (req.action === 'pageReq') return out_({ ok: true, pages: pageRequest_(req, me) });
    if (req.action === 'assign') return out_({ ok: true, staff: assign_(req.id, req.staff, me) });
    if (req.action === 'accounts') return out_({ ok: true, accounts: accounts_() });
    return out_({ ok: false, error: 'عملية غير معروفة' });
  } catch (x) { return out_({ ok: false, error: String(x && x.message || x) }); }
}

// زر ▶ للتجربة: يتأكد إن المفتاح شغال ويطبع عدد الحسابات والحملات
function test() { Logger.log(token_() ? 'المفتاح موجود ✓' : 'المفتاح مو موجود ✗'); if (!token_()) return; Logger.log('الحسابات الإعلانية الظاهرة للبرنامج: ' + accounts_(true).length); let t0 = Date.now(); const d = campaigns_(true); Logger.log('وقت جلب الحملات: ' + Math.round((Date.now() - t0) / 1000) + ' ثانية'); t0 = Date.now(); const ins = insights_(d.camps.slice(0, 50).map(x => x.id), true); Logger.log('وقت جلب أرقام 50 حملة: ' + Math.round((Date.now() - t0) / 1000) + ' ثانية · ' + Object.keys(ins).filter(k => ins[k].spend).length + ' بيها صرف'); Logger.log('الحسابات: ' + d.accounts + ' · الحملات: ' + d.camps.length); }
function scopes_() { SpreadsheetApp.openById('x'); UrlFetchApp.fetch('x'); }
