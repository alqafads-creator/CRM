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
  // قسم الحسابات: المدير، إيلاف، قسم البرمجة، قسم الترويج، وشهد ومريم من الإداريين
  const ok = role === 'admin' || name === 'ايلاف' || /الترويج|البرمجة/.test(dept) || ['شهد', 'مريم ادارة'].indexOf(name) >= 0;
  if (ok) return { name: name, boss: role === 'admin', staff: staffList_(rows) };
  c.put('pr_fails', String(fails + 1), 600); return null;
}

function staffList_(rows) { // موظفات قسم الترويج (للتعيين والفلتر)
  return JSON.parse(rows).filter(x => String(x[4] || '').trim() === 'الترويج' && String(x[3]).trim() !== 'لا').map(x => String(x[0]).trim()).filter((v, i, a) => v && a.indexOf(v) === i);
}
// تعيين الحملات للموظفات: محفوظ بخصائص السكربت {رقم الحملة: اسم الموظفة}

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
// عدة طلبات مجمّعة سوية (بالتوازي). إذا كوكل رفض، نرجع نرسلها وحدة ورا وحدة
// كتابة على Meta (تعديل/حذف) بطلب مجمّع واحد. ops: [{method:'POST'|'DELETE', url:'رقم?…', body:{…}}]
function metaErr_(e) { // رسالة Meta كاملة: العنوان + التفاصيل + الرقم
  if (!e) return 'ما انحفظ';
  if (/global id \d+ is not allowed/i.test(String(e.message || ''))) return 'هذا مو رقم الصفحة (رقم ملف شخصي). افتح صفحة العميل واضغط زر «رقم الصفحة» بالمفضلة وحط الرقم اللي يطلع';
  const parts = [e.error_user_title, e.error_user_msg, e.message].filter((v, i, a) => v && a.indexOf(v) === i);
  return parts.join(' · ') + ' [' + (e.code || '') + (e.error_subcode ? '/' + e.error_subcode : '') + ']';
}
function write_(ops, tok) {
  const r = fetchRetry_('https://graph.facebook.com', { method: 'post', payload: { batch: JSON.stringify(ops.map(o => { const q = o.body ? Object.keys(o.body).map(k => k + '=' + encodeURIComponent(o.body[k])).join('&') : ''; return o.method === 'DELETE' ? { method: 'DELETE', relative_url: VER + o.url + (q ? '?' + q : '') } : { method: 'POST', relative_url: VER + o.url, body: q }; })), include_headers: 'false' }, headers: { Authorization: 'Bearer ' + (tok || token_()) }, muteHttpExceptions: true });
  const j = JSON.parse(r.getContentText() || '[]'); if (!Array.isArray(j)) throw new Error('Meta: ' + ((j.error && (j.error.error_user_msg || j.error.message)) || 'ما انحفظ'));
  return j.map(x => { const b = x && x.body ? JSON.parse(x.body) : {}; if (!x || x.code !== 200) throw new Error('Meta: ' + metaErr_(b.error)); return b; });
}
// صورة المنشور للقطة الشاشة (تنجاب من هنا لأن المتصفح ما يسمح يرسم صور فيسبوك مباشرة)
// ---- صفحات العملاء: نطلب صلاحية على الصفحة، والعميل يوافق من Meta ----
// إذا Meta ما رجّع الرقم: نقرا صفحة فيسبوك العامة ونطلّع رقمها منها
function pageIdFromHtml_(u) {
  const ua = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36';
  const pats = [/"pageID":"(\d{6,})"/, /fb:\/\/page\/\??(?:id=)?(\d{6,})/, /fb:\/\/profile\/(\d{6,})/, /"delegate_page_id":"(\d{6,})"/, /"page_id":"(\d{6,})"/, /"userID":"(\d{6,})"/, /"profile_owner":\{"id":"(\d{6,})"/];
  // صفحة «إضافة الصفحة» العامة مال فيسبوك تحتوي رقم الصفحة (pageID) بدون تسجيل دخول
  for (const url of ['https://www.facebook.com/plugins/page.php?href=' + encodeURIComponent('https://www.facebook.com/' + u), 'https://www.facebook.com/' + encodeURIComponent(u)]) {
    try {
      const r = UrlFetchApp.fetch(url, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': ua, 'Accept-Language': 'en-US,en;q=0.9' } });
      const h = r.getContentText() || '';
      for (const re of pats) { const m = h.match(re); if (m && m[1] !== '0') return m[1]; }
    } catch (e) {}
  }
  return '';
}
// روابط المشاركة (facebook.com/share/… أو fb.me) تتحول للرابط الحقيقي مال الصفحة
function unshare_(link) {
  if (!/facebook\.com\/share\/|fb\.me\/|on\.fb\.me\//i.test(link)) return link;
  let u = /^https?:/i.test(link) ? link : 'https://' + link;
  for (let i = 0; i < 5; i++) {
    let r; try { r = UrlFetchApp.fetch(u, { followRedirects: false, muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36' } }); } catch (e) { break; }
    const h = r.getAllHeaders(), loc = h.Location || h.location; if (!loc) break;
    u = String(Array.isArray(loc) ? loc[0] : loc); if (/^\//.test(u)) u = 'https://www.facebook.com' + u;
    const nx = u.match(/[?&]next=([^&]+)/); if (/\/login/i.test(u) && nx) u = decodeURIComponent(nx[1]);
    if (!/facebook\.com\/share\/|fb\.me\//i.test(u) && !/\/login/i.test(u)) return u;
  }
  throw new Error('رابط المشاركة ما انفتح. افتح الصفحة وانسخ رابطها من شريط العنوان، أو حط رقم الصفحة');
}
// «طلب رقم الصفحة»: يفتح صفحة فيسبوك العامة (الرابط اللي يلصقه المستخدم فقط) ويقرا منها رقم الصفحة واسمها
function pageLookup_(link) {
  link = unshare_(String(link || '').trim()); if (!link) throw new Error('الصق رابط صفحة العميل');
  if (/^\d{6,}$/.test(link)) link = 'https://www.facebook.com/profile.php?id=' + link;
  if (!/^https?:\/\//i.test(link)) link = 'https://www.facebook.com/' + link.replace(/^\/+/, '');
  const u = link.replace(/^https?:\/\/(m|mbasic|web|ar-ar|ar)\.facebook\.com/i, 'https://www.facebook.com').replace(/^https?:\/\/facebook\.com/i, 'https://www.facebook.com');
  if (!/^https:\/\/www\.facebook\.com\//i.test(u)) throw new Error('هذا مو رابط فيسبوك');
  const r = UrlFetchApp.fetch(u, { muteHttpExceptions: true, followRedirects: true, headers: { 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36', 'Accept-Language': 'ar,en;q=0.8' } });
  const h = r.getContentText() || '';
  const m = h.match(/"associated_page_id":"(\d{6,})"/) || h.match(/"delegate_page_id":"(\d{6,})"/);
  const t = (h.match(/<meta property="og:title" content="([^"]*)"/) || h.match(/<title>([^<]*)<\/title>/) || [])[1] || '';
  const name = t.replace(/&#x([0-9a-f]+);/gi, (x, c) => String.fromCodePoint(parseInt(c, 16))).replace(/&#(\d+);/g, (x, c) => String.fromCodePoint(Number(c))).replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/\s*\|\s*Facebook\s*$/i, '').trim();
  if (!m) throw new Error('ما لكيت رقم الصفحة بهذا الرابط. تأكد إنه رابط صفحة (مو حساب شخصي أو منشور)');
  return { id: m[1], name: /^(Facebook|Log in|تسجيل الدخول)/i.test(name) ? '' : name };
}
function pageId_(link) {
  link = unshare_(String(link || '').trim());
  // رقم «الملف الشخصي» للصفحة (مثل 615…) ما يقبله Meta: نحوله لرقم الصفحة الحقيقي
  if (/^\d{6,}$/.test(link)) return link;
  if (/profile\.php|\/people\//i.test(link)) throw new Error('هذا رابط ما بيه رقم الصفحة. افتح الصفحة واضغط زر «رقم الصفحة» بالمفضلة وحط الرقم هنا');
  let m = link.match(/[?&]id=(\d{6,})/); if (m) return m[1];
  m = link.match(/facebook\.com\/(?:pg\/)?([^\/?#]+)/i); if (!m || /^(share|profile\.php|groups|people)$/i.test(m[1])) throw new Error('حط رابط الصفحة نفسها (مثل facebook.com/اسم-الصفحة) أو رقمها');
  m = link.match(/-(\d{6,})\/?$/); if (m) return m[1];
  const u = link.match(/facebook\.com\/(?:pg\/)?([^\/?#]+)/i)[1];
  try { const j = batch_([encodeURIComponent(u) + '?fields=id'])[0]; if (j && j.id) return j.id; } catch (e) {}
  throw new Error('ما كدرت أعرف رقم الصفحة من الرابط. افتح الصفحة واضغط زر «رقم الصفحة» بالمفضلة وحط الرقم هنا');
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
// إلغاء طلب ما وافق عليه العميل بعد (الموافق عليه ما ينلغى من هنا)
function pageCancel_(p) {
  const id = String(p.id || '').replace(/\D/g, ''); const L = pageReqs_(), x = L.find(r => r.id === id); if (!x) throw new Error('الطلب مو موجود');
  if (pagesList_().find(r => r.id === id && r.ok)) throw new Error('العميل وافق على هذي الصفحة، ما ينلغى الطلب من هنا');
  try { write_([{ method: 'DELETE', url: BM_ID + '/client_pages', body: { page_id: id } }]); } catch (e) { if (!/does not exist|not found|nonexisting|#100/i.test(e.message)) throw e; }
  PropertiesService.getScriptProperties().setProperty('pr_pages', JSON.stringify(L.filter(r => r.id !== id)));
  return pagesList_();
}
function accCancel_(p) {
  const n = String(p.id || '').replace(/\D/g, ''), id = 'act_' + n; const L = accReqs_(); if (!L.find(r => r.id === id)) throw new Error('الطلب مو موجود');
  if (accList_().find(r => r.id === id && r.ok)) throw new Error('العميل وافق على هذا الحساب، ما ينلغى الطلب من هنا');
  try { write_([{ method: 'DELETE', url: BM_ID + '/client_ad_accounts', body: { adaccount_id: id } }]); } catch (e) { if (!/does not exist|not found|nonexisting|#100/i.test(e.message)) throw e; }
  PropertiesService.getScriptProperties().setProperty('pr_accreqs', JSON.stringify(L.filter(r => r.id !== id)));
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
// أسماء الحسابات بـ Meta مثل «اسم الشخص/اسم المحل \ شخصي»: نقسمها لأجزاء ونطابق كل جزء ويّا اسم الشركة أو اسم العميل
const NOISE_ = ['شخصي', 'مصادقه', 'مصادقة', 'اخلاءمسؤوليه', 'اخلاءمسؤووليه', 'بكسل', 'حسابشخصي'];
function segs_(name) { return String(name || '').split(/[\/\\|+]+/).map(x => norm_(x)).filter(x => x.length >= 4 && NOISE_.indexOf(x) < 0 && !/^حساب/.test(x)); }
function accScore_(a, nc, nl) { // كلما أعلى كلما أوثق · كلمة قصيرة عامة (مثل «صيانة») ما تطابق اسم طويل
  const has = (x, y) => { if (x.length < 4 || y.length < 4) return false; const [s, l] = x.length <= y.length ? [x, y] : [y, x]; return l.includes(s) && s.length / l.length >= 0.5; };
  if (nc.length >= 8 && a.n.includes(nc)) return 4;
  if (a.segs.some(sg => has(sg, nc))) return 3;
  if (nl.length >= 8 && a.n.includes(nl)) return 2;
  if (a.segs.some(sg => has(sg, nl))) return 1;
  return 0;
}
function bestAcc_(accs, nc, nl) { let best = null, bs = 0; accs.forEach(a => { const sc = accScore_(a, nc, nl); if (sc > bs) { bs = sc; best = a; } }); return best; }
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
  const accs = accounts_(false).map(a => ({ id: a.id, name: a.name, n: norm_(a.name), segs: segs_(a.name), own: !!a.own })), out = [], used = {};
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
    const co = String(r[0]).trim(), cl = String(r[2]).trim(), nc = norm_(co), nl = norm_(cl);
    const hit2 = bestAcc_(accs, nc, nl);
    const man = L['co:' + nc] && L['co:' + nc].meta, a2 = man ? accs.find(a => a.id === man) : hit2;
    if (a2) used[a2.id] = 1; // هذا الحساب إله عميل بالمتابعة
    if (!a2) return; // العميل اللي ما إله حساب إعلاني ما يطلع
    if (!bg[i].some(red) && !appRed(r)) return; // العميل الأحمر بالمتابعة = انتهى اشتراكه
    out.push({ co: co || cl, cl: cl, key: 'co:' + nc, acc: a2.id, accName: a2.name, manual: !!man });
  });
  // حسابات إعلانية بحساب الأعمال ما إلها أي شركة بالمتابعة (عدا حسابات قاف نفسها)
  Object.keys(L).forEach(k => { if (L[k] && L[k].meta) used[L[k].meta] = used[L[k].meta] || (k.indexOf('co:') === 0 ? 1 : 0); });
  accs.filter(a => !used[a.id] && !a.own).sort((x, y) => String(x.name).localeCompare(String(y.name), 'ar'))
    .forEach(a => out.push({ co: a.name, cl: '', key: 'acc:' + a.id, acc: a.id, accName: a.name, orphan: true }));
  return out;
}

function forget_() { CacheService.getScriptCache().removeAll(['pr_accs', 'pr_accs2']); }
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
  const cc = CacheService.getScriptCache(), h = !force && cc.get('pr_accs2'); if (h) return JSON.parse(h);
  const f = { fields: 'id,name,account_status,disable_reason,currency,amount_spent,balance', limit: 200 };
  const seen = {}, all = [];
  ['owned_ad_accounts', 'client_ad_accounts'].forEach(e => { try { graphAll_(BM_ID + '/' + e, f).forEach(a => { if (!seen[a.id]) { seen[a.id] = 1; if (e === 'owned_ad_accounts') a.own = true; all.push(a); } }); } catch (x) {} });
  try { cc.put('pr_accs2', JSON.stringify(all), 600); } catch (e) {}
  return all;
}
// الحملات: الشغالة + المرفوضة + اللي بيها مشكلة + قيد المراجعة (الواكفة والمنتهية ما تنجاب)
// خطوتين حتى تطلع القائمة بسرعة: 1) الحملات بلا أرقام (طلب لكل 25 حساب)  2) الأرقام (الصرف والنتائج) بطلبات متوازية
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}'), me = who_(req.pin);
    if (!me) return out_({ ok: false, error: 'الرمز غلط أو ما عندك صلاحية على قسم الحسابات' });
    if (req.action === 'login') return out_({ ok: true, name: me.name, boss: me.boss, staff: me.staff, linked: !!token_() });
    if (!token_()) return out_({ ok: false, error: 'البرنامج بعده ما مربوط بـ Meta' });
    if (req.action === 'clientInfo') return out_({ ok: true, info: clientInfo_(req.acc) });
    if (req.action === 'findPage') return out_({ ok: true, pages: findPage_(req.q) });
    if (req.action === 'rmStep') return out_({ ok: true, res: rmStep_(req) });
    if (req.action === 'ends') return out_({ ok: true, ends: endsToday_(!!req.force) });
    if (req.action === 'links') return out_({ ok: true, links: linksAll_() });
    if (req.action === 'followLinks') return out_({ ok: true, links: linksAll_(), accounts: accounts_(false).map(x => ({ id: x.id, name: x.name })) });
    if (req.action === 'setLink') return out_({ ok: true, links: setLink_(req) });
    if (req.action === 'accReqs') return out_({ ok: true, list: accList_() });
    if (req.action === 'accReq') return out_({ ok: true, list: accRequest_(req, me) });
    if (req.action === 'pages') { const pg = pagesList_(); let n = ''; try { const la = JSON.parse(PropertiesService.getScriptProperties().getProperty('pr_lastassign') || '{}'); n = (la.bad || []).join(' · '); } catch (e) {} return out_({ ok: true, pages: pg, note: n }); }
    if (req.action === 'pageLookup') return out_({ ok: true, page: pageLookup_(req.link) });
    if (req.action === 'pageCancel') return out_({ ok: true, pages: pageCancel_(req) });
    if (req.action === 'accCancel') return out_({ ok: true, list: accCancel_(req) });
    if (req.action === 'pageReq') return out_({ ok: true, pages: pageRequest_(req, me) });
    if (req.action === 'accounts') return out_({ ok: true, accounts: accounts_() });
    return out_({ ok: false, error: 'عملية غير معروفة' });
  } catch (x) { return out_({ ok: false, error: String(x && x.message || x) }); }
}

// زر ▶ للتجربة: يتأكد إن المفتاح شغال ويطبع عدد الحسابات والحملات
function test() { Logger.log(token_() ? 'المفتاح موجود ✓' : 'المفتاح مو موجود ✗'); if (!token_()) return; Logger.log('الحسابات الإعلانية الظاهرة للبرنامج: ' + accounts_(true).length); Logger.log('اقتراحات الحذف: ' + endsToday_().length); }
