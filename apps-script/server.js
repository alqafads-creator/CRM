/**
 * QAF CRM – منطق الخادم. هذا الملف يُقرأ تلقائياً من GitHub عن طريق Loader.gs.
 * لا تلصقه بـ Apps Script. أي تعديل هنا يشتغل خلال دقائق بدون نشر جديد.
 * الرموز السرية (ADMIN_PIN و STAFF_PIN) تجي من Loader.gs، ولا تنكتب هنا أبداً.
 */
const MONEY_ID  = '1p86cHti9zcxG6iQw2eov1vz93l6Bt4p5AOM8l7j5rIY'; // خاص جدا 2026
const MONEY_YEAR = 2026;
const MONEY_NEXT_ID = ''; // خاص جدا 2027: حط رابطه هنا قبل 28 كانون الأول
// شهر الخاص جدا يبدي من 28 بالشهر: من يوم 28 وطالع الوصل ينزل بتبويب الشهر الجاي
const FOLLOW_ID = '183bhEBNORFWyiX4NQsHvYtjth34GhjeXvp0TbqVBo3c'; // 12- 2026
const FOLLOW_TAB = 'متابعة';
const DEBT_ID   = '1rIOkKiKDk2j-VGKRHW6G-6LX5COs_Lr348uWw8t7y2s'; // ادارة مهام
const DEBT_TAB  = 'نسخة من الورقة1';

// ألوان شيت المتابعة: أصفر مطلوب فلوس، أبيض غير مطلوب، أحمر منتهي اشتراكه
const COLOR_OWE = '#ffff00', COLOR_OK = '#ffffff', COLOR_EXPIRED = '#ff0000';
const FOLLOW_COLS = 40; // الشكل القديم: A إلى AN (يبقى احتياط)
// شكل ملف المتابعة يتحدد من الملف نفسه: سطر «اسم الشركة»، وإذا بعده عمود «تأكيد الهوية»
const LAY_ = {};
function lay_(sh) {
  const key = sh.getParent().getId() + '|' + sh.getSheetId(); if (LAY_[key]) return LAY_[key];
  const top = sh.getRange(1, 1, Math.min(8, Math.max(1, sh.getLastRow())), Math.min(10, sh.getMaxColumns())).getDisplayValues();
  let h = top.findIndex(r => String(r[0]).trim() === 'اسم الشركة'); if (h < 0) h = 3;
  const hr = top[h] || []; let di = hr.findIndex(x => /^\d{1,2}\s*-\s*\d{1,2}$/.test(String(x).trim())); // أول عمود يوم مثل 1-1
  if (di < 0) di = 8; // الشكل القديم
  const idc = di === 8; const d0 = di + 1;
  return (LAY_[key] = { hdr: h + 1, first: h + 2, d0: d0, cols: d0 + 31, idc: idc ? 8 : 0 });
}
const dayCol_ = (sh, d) => lay_(sh).d0 - 1 + Number(d);
const cols_ = (sh) => lay_(sh).cols;

const BLOCKS = {
  zayouna: { col: 2,  short: 'زيونة',   pre: 'ز' }, // B:D
  mansour: { col: 8,  short: 'منصور',   pre: 'م' }, // H:J
  online:  { col: 14, short: 'اونلاين', pre: 'ا' }  // N:P
};

let USER_ = null;
const GROUPS_ = { 'المدير': 'admin', 'الإداريين': 'office', 'الموظفين': 'staff' }; // رموز المجموعات بشيت المستخدمين
function doGet(e) {
  if (e && e.parameter && e.parameter.perf) return ContentService.createTextOutput(CacheService.getScriptCache().get('qaf_perf') || '[]').setMimeType(ContentService.MimeType.JSON); // قياس السرعة (أسماء العمليات والوقت بس)
  return out_({ ok: true, app: 'qaf-admin', v: String(PropertiesService.getScriptProperties().getProperty('qs_ver') || '').slice(0, 7) }); // v = نسخة الكود الشغالة
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (e && e.__tick === true && req.action === 'bgTick') return out_({ ok: true, ran: bgTick_() });
    if (e && e.__tick === true && req.action === 'backupNow') return out_({ ok: true, done: backupWeekly_(true) }); // زر ▶ backupNow بالمشغّل // من مؤقت Google بس (ما يوصل من الإنترنت)
    PERF_ = { a: String(req.action || ''), t: Date.now() };
    if (req.action === 'pushSeen') { const q = req.params || {}; pushSeen_(String(q.dev || ''), String(q.id || '')); return out_({ ok: true }); }
    if (req.action === 'pushPull') { const dv = String((req.params || {}).dev || ''); const it = pushPull_(dv); return out_({ ok: true, items: it, last: it.length ? null : pushLast_(dv) }); } // من service worker (بدون رمز، بمفتاح الجهاز)
    if (req.action === 'portal') return out_(Object.assign({ ok: true }, portalPublic_(req))); // بوابة العميل: رابطه + آخر 4 أرقام (بدون رمز)
    const who = auth_(req.pin); const role = who.role; USER_ = who;
    const a = req.action, p = req.params || {};
    // الموظف: المتابعة وشريطه بس
    const PUSH_ACTS = ['pushKey', 'pushSub', 'pushOff', 'pushTest', 'pushFlush']; // إشعارات التلفون لكل الموظفين
    if (role === 'slip' && ['login', 'mySlip', 'notif', 'notifSeen', 'attMe', 'attPunch', 'leaveReq'].concat(PUSH_ACTS).indexOf(a) < 0) throw new Error('هذا القسم مو ضمن صلاحيتك'); // الاستوديو والكول سنتر: شريط الراتب بس
    if (role === 'staff' && ['login', 'get', 'colors', 'saveNote', 'delNote', 'portalLink', 'portalGet', 'portalNeed', 'mySlip', 'notif', 'notifSeen', 'attMe', 'attPunch', 'leaveReq'].concat(PUSH_ACTS).indexOf(a) < 0) throw new Error('هذا القسم مو ضمن صلاحيتك');
    if (role === 'staff' && a === 'get' && String(p.id) !== followId_()) throw new Error('هذا القسم مو ضمن صلاحيتك');
    // ---- أقفال المدير: الوصولات / المتابعة (المدير وايلاف ما ينقفل عليهم) ----
    const BOSS = role === 'admin' || role === 'manager', LK = locks_();
    if (!BOSS && LK.rec && a === 'saveReceipt') throw new Error('🔒 الوصولات مقفولة حالياً');
    if (!BOSS && LK.fol && ['saveNote', 'delNote', 'saveRow', 'followMove', 'followDel', 'followColor', 'followComp'].indexOf(a) >= 0) throw new Error('🔒 المتابعة مقفولة حالياً (مشاهدة بس)');
    if (a === 'setLock') { if (!BOSS) throw new Error('للمدير بس'); return out_({ ok: true, locks: lockSet_(p) }); }
    if (a === 'login') { const fm = role === 'slip' ? null : followInfo_(); return out_({ ok: true, locks: LK, flim: FOLLOW_LIMIT[who.name] || null, role: role, name: who.name || '', dept: who.dept || '', follow: fm, att: role === 'admin' || !!attLive_(), money: role === 'admin' ? (() => { const m = {}; m[MONEY_YEAR] = MONEY_ID; const nx = moneyNextId_(); if (nx) m[MONEY_YEAR + 1] = nx; return m; })() : null }); }
    if (a === 'links') { need_(role, 'admin'); return out_({ ok: true, links: linksList_() }); }
    if (a === 'setLink') { need_(role, 'admin'); return out_({ ok: true, links: setLink_(p) }); }
    if (a === 'pushFlush') return out_({ ok: true, n: pushFlush_() });
    if (a === 'pushKey') return out_({ ok: true, key: vapidPub_() });
    if (a === 'pushSub') return out_({ ok: true, dev: pushSub_(p, who, role) });
    if (a === 'pushOff') { pushOff_(String(p.dev || '')); return out_({ ok: true }); }
    if (a === 'pushTest') { pushTest_(String(p.dev || '')); return out_({ ok: true }); }
    if (a === 'rollState') { need_(role, 'admin'); return out_({ ok: true, roll: rollState_() }); }
    if (a === 'rollPreview') { need_(role, 'admin'); return out_({ ok: true, roll: rollPlan_(false) }); }
    if (a === 'rollDo') { need_(role, 'admin'); const L = LockService.getScriptLock(); L.waitLock(30000); try { return out_({ ok: true, roll: rollPlan_(true) }); } finally { L.releaseLock(); } }
    if (a === 'staffAll') { need_(role, 'admin'); return out_({ ok: true, staff: staffAll_(), names: salaryNames_() }); }
    if (a === 'portalLink') return out_(Object.assign({ ok: true }, portalLink_(p)));
    if (a === 'portalGet') return out_(Object.assign({ ok: true }, portalGet_(p)));
    if (a === 'portalNeed') return out_(Object.assign({ ok: true }, portalNeed_(p, who)));
    if (a === 'staffQr') { need_(role, 'admin'); return out_({ ok: true, staff: staffQr_(p) }); }
    if (a === 'staffDel') { need_(role, 'admin'); return out_({ ok: true, result: staffDel_(p) }); }
    if (a === 'staffSave') { need_(role, 'admin'); return out_({ ok: true, staff: staffSave_(p) }); }
    if (a === 'mySlip') { if (attLive_() && !p.month) try { attSyncOne_(who.name); } catch (e) {} return out_({ ok: true, slip: mySlip_(who, p) }); }
    if (a === 'salaryPaid') { need_(role, 'admin'); return out_(Object.assign({ ok: true }, salaryPaid_(p, who))); }
    if (a === 'followComp') { need_(role, 'admin'); return out_(Object.assign({ ok: true }, followComp_(p, who))); }
    if (a === 'followFor') { need_(role, 'admin'); return out_({ ok: true, follow: followFor_(p) }); }
    if (a === 'slipMonth') { need_(role, 'admin'); return out_({ ok: true, slip: slipMonth_(p) }); }
    if (a === 'notif') return out_({ ok: true, notif: notifList_(who, role), locks: locks_(), reload: Number(PropertiesService.getScriptProperties().getProperty('reload_at') || 0) });
    if (a === 'reloadAll') { need_(role, 'admin'); const t = Date.now(); PropertiesService.getScriptProperties().setProperty('reload_at', String(t)); return out_({ ok: true, reload: t }); }
    if (a === 'cashCount') { need_(role, 'admin'); return out_({ ok: true, cash: cashCount_(p) }); }
    if (a === 'cashReport') { need_(role, 'admin'); return out_({ ok: true, cash: cashReport_(p) }); }
    if (a === 'recLog') { need_(role, 'admin'); let all = []; logSheetsAll_().forEach(lg => { const n = lg.getLastRow() - 1; if (n > 0) all = all.concat(lg.getRange(2, 1, n, 15).getDisplayValues()); }); const n = all.length;
      const log = n > 0 ? all.filter(r => !/ملغي|فحص/.test(String(r[14])) && num_(r[11]) > 0).map(r => ({ br: String(r[3]).trim(), day: String(r[2]).trim(), k: Math.round(num_(r[11]) / 100) / 10 })) : [];
      return out_({ ok: true, log: log }); }
    if (a === 'expMonth') { need_(role, 'admin'); const ym = /^\d{4}-\d{2}$/.test(String(p.ym || '')) ? String(p.ym) : ''; if (!ym) throw new Error('شهر غلط'); let mt = null; try { mt = moneyTabYm_(ym); } catch (e) {} return out_({ ok: true, exp: expList_(mt, ym, cashAt_()).all }); }
    if (a === 'expDel') { need_(role, 'admin'); return out_(expDel_(p)); }
    if (a === 'expAdd') { need_(role, 'admin'); expAdd_(p, who.name); return out_({ ok: true }); }
    if (a === 'notifSeen') { notifSeen_(p, who); return out_({ ok: true }); }
    if (a === 'notifSend') { need_(role, 'admin'); return out_({ ok: true, sent: notifSend_(p) }); }
    if (a === 'notifSent') { need_(role, 'admin'); return out_({ ok: true, sent: notifSent_() }); }
    if (a === 'notifEdit') { need_(role, 'admin'); return out_({ ok: true, sent: notifEdit_(p) }); }
    if (a === 'attMe') return out_({ ok: true, att: attMe_(who, role) });
    if (a === 'attPunch') return out_({ ok: true, punch: attPunch_(p, who, role), att: attMe_(who, role) });
    if (a === 'leaveReq') return out_({ ok: true, att: leaveReq_(p, who, role) });
    if (a === 'attKey') return out_({ ok: true, key: attKey_(p, role) });
    if (a === 'attShift') { if (role !== 'admin' && role !== 'manager') throw new Error('للمدير بس'); return out_({ ok: true, board: attShift_(p) }); }
    if (a === 'attHoliday') { need_(role, 'admin'); return out_({ ok: true, hol: attHoliday_(p) }); }
    if (a === 'attHolidayDel') { need_(role, 'admin'); return out_({ ok: true, hol: attHolidayDel_(p) }); }
    if (a === 'attBoard') { need_(role, 'admin'); return out_({ ok: true, board: attBoard_() }); }
    if (a === 'leaveDecide') { need_(role, 'admin'); return out_({ ok: true, board: leaveDecide_(p) }); }
    if (a === 'attExcuse') { need_(role, 'admin'); return out_({ ok: true, board: attExcuse_(p) }); }
    if (a === 'attSync') { need_(role, 'admin'); return out_({ ok: true, sync: attSyncAll_(), board: attBoard_() }); }
    if (a === 'attIp') { const ips = attIpSave_(p, who, role); return out_({ ok: true, ips: ips }); }
    if (a === 'attIps') { if (role !== 'admin' && role !== 'office') throw new Error('للإداريين والمدير بس'); return out_({ ok: true, ips: attIps_() }); }
    if (a === 'userPin') { need_(role, 'admin'); CacheService.getScriptCache().remove('qaf_users'); const u = userRows_().find(x => x.name === String(p.name || '').trim()); if (!u || !u.pin) throw new Error('ماكو رمز لهالشخص'); return out_({ ok: true, pin: u.pin }); }
    if (a === 'codes') { need_(role, 'admin'); return out_({ ok: true, codes: codes_() }); }
    if (a === 'codeSet') { need_(role, 'admin'); return out_({ ok: true, codes: codeSet_(p) }); }
    if (a === 'users') { need_(role, 'admin'); return out_({ ok: true, users: users_() }); }
    if (a === 'userSave') { need_(role, 'admin'); return out_({ ok: true, users: userSave_(p) }); }
    if (a === 'followMove') { if (!fboss_(role, who.name)) need_(role, 'admin'); return out_({ ok: true, result: followMove_(p, who.name) }); }
    if (a === 'followDel' || a === 'followColor') { need_(role, 'admin'); return out_({ ok: true, result: followEdit_(a, p) }); }
    if (a === 'saveRow') {
      if (FOLLOW_LIMIT[who.name]) throw new Error('تعديل بيانات العميل مو ضمن صلاحيتچ');
      const keys = Object.keys((p && p.f) || {});
      const ok = role === 'admin' || role === 'manager' || (role === 'office' && keys.length === 1 && keys[0] === 'ph'); // الإداريين: رقم العميل بس
      if (!ok) throw new Error(role === 'office' ? 'الإداريين يعدلون رقم العميل وأعمدة التواريخ بس' : 'تعديل بيانات العميل للمديرة بس');
      return out_({ ok: true, result: saveRow_(p) });
    }
    if (a === 'get') return out_({ ok: true, values: get_(role, p.id, p.range) });
    if (a === 'colors') return out_({ ok: true, colors: colors_() });
    if (a === 'tabs') { need_(role, 'admin'); const nx = moneyNextId_(), y = Number(p.year) || MONEY_YEAR; const id = y === MONEY_YEAR + 1 ? nx : MONEY_ID; if (!id) throw new Error('ملف خاص جدا ' + y + ' مو مربوط');
      return out_({ ok: true, id: id, year: y, years: [MONEY_YEAR].concat(nx ? [MONEY_YEAR + 1] : []), tabs: SpreadsheetApp.openById(id).getSheets().filter(s => !s.isSheetHidden()).map(s => s.getName()), gids: SpreadsheetApp.openById(id).getSheets().filter(s => !s.isSheetHidden()).reduce((o, s) => { o[s.getName().replace(/\s/g, '')] = s.getSheetId(); return o; }, {}) }); }
    if (a === 'saveReceipt') return out_({ ok: true, result: saveReceipt_(p, role) });
    if (a === 'cancelReceipt') { need_(role, 'admin'); return out_({ ok: true, result: cancelReceipt_(p) }); }
    if (a === 'receiptsDay') { need_(role, 'admin'); return out_({ ok: true, day: receiptsDay_(p) }); }
    if (a === 'salaries') { need_(role, 'admin'); return out_({ ok: true, staff: salaries_(p) }); }
    if (a === 'salaryDel') { need_(role, 'admin'); return out_({ ok: true, result: salaryDel_(p) }); }
    if (a === 'salaryAdd') { need_(role, 'admin'); return out_({ ok: true, result: salaryAdd_(p) }); }
    if (a === 'saveNote') return out_({ ok: true, result: saveNote_(p, role, who.name) });
    if (a === 'delNote') return out_({ ok: true, result: delNote_(p, fboss_(role, who.name) ? 'admin' : role, who.name) });
    if (a === 'recMonth') { // المدير: كلشي. شهد ومريم: اليوم بس. سبا وسلى: اليوم والمنصور بس
      const nm = String(who.name || '').trim(), boss = FOLLOW_BOSS.indexOf(nm) >= 0, mans = REC_MANSOUR.indexOf(nm) >= 0;
      if (role !== 'admin') { if (!(role === 'office' && (boss || mans))) throw new Error('ما عندك صلاحية'); p.day = fmt_(new Date(), 'yyyy-MM-dd'); p.y = 0; p.m = 0; if (mans) p.br = 'منصور'; }
      return out_(Object.assign({ ok: true, scope: role === 'admin' ? 'all' : (mans ? 'mansour' : 'today') }, recMonth_(p))); }
    if (a === 'archiveSearch') return out_({ ok: true, clients: archiveSearch_(p.q) });
    if (a === 'archiveClient') return out_({ ok: true, file: archiveClient_(p.id) });
    throw new Error('طلب غير معروف');
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

let PUSH_PEND = false, PERF_ = null;
// قياس: آخر 300 طلب (العملية + الوقت بالملي ثانية + الدور) — بدون أي بيانات
function perf_(o) {
  if (!PERF_) return; const ms = Date.now() - PERF_.t, a = PERF_.a; PERF_ = null;
  try { const c = CacheService.getScriptCache(), l = JSON.parse(c.get('qaf_perf') || '[]'); l.push([a, ms, (USER_ && USER_.role) || '', fmt_(new Date(), 'HH:mm:ss'), o && o.ok ? 1 : 0]); c.put('qaf_perf', JSON.stringify(l.slice(-300)), 21600); } catch (e) {}
}
function out_(o) {
  perf_(o);
  if (PUSH_PEND && o && o.ok) o._push = 1; // الصفحة تطلب الإرسال بطلب منفصل (حتى ما يتأخر الحفظ)
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function auth_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 10) throw new Error('محاولات كثيرة. انتظر 10 دقايق.');
  pin = String(pin || '').trim();
  const rows = pin ? userRows_() : [];
  const set = (role) => rows.some(r => GROUPS_[r.name] === role); // رمز المجموعة صار بالجدول (انغيّر أو انوقف) فالقديم ما يشتغل
  if (pin) { const u = rows.find(r => r.pin === pin && r.active); if (u) return { role: u.role, name: GROUPS_[u.name] ? '' : u.name, dept: u.dept || '' }; }
  if (pin && pin === ADMIN_PIN && !set('admin')) return { role: 'admin', name: '' };
  if (pin && pin === STAFF_PIN && !set('office')) return { role: 'office', name: '' }; // رمز الإداريين (شهد، مريم، سبا، سلى): كل أعمدة التواريخ
  cache.put('fails', String(fails + 1), 600);
  throw new Error('الرمز غلط');
}

function locks_() { const pr = PropertiesService.getScriptProperties(); return { rec: pr.getProperty('lock_rec') === '1', fol: pr.getProperty('lock_fol') === '1' }; }
function lockSet_(p) {
  const k = p.kind === 'rec' ? 'lock_rec' : p.kind === 'fol' ? 'lock_fol' : ''; if (!k) throw new Error('نوع القفل غلط');
  const pr = PropertiesService.getScriptProperties(); if (p.on) pr.setProperty(k, '1'); else pr.deleteProperty(k);
  return locks_();
}
function need_(role, want) {
  if (want === 'admin' && role !== 'admin') throw new Error('هذا القسم للإدارة بس');
}

function get_(role, id, range) {
  if (id === MONEY_ID || (id && id === moneyNextId_())) need_(role, 'admin');
  else if (id !== followId_() && id !== FOLLOW_ID && id !== DEBT_ID) throw new Error('شيت غير مسموح');
  const m = String(range || '').match(/^'?(.+?)'?!([A-Z]+\d+:[A-Z]+\d+)$/);
  if (!m) throw new Error('نطاق غير صحيح');
  const ssx = SpreadsheetApp.openById(id);
  const sh = ssx.getSheetByName(m[1]) || ssx.getSheets().find(x => x.getName().replace(/\s/g, '') === m[1].replace(/\s/g, ''));
  if (!sh) throw new Error('ما لكيت تبويب «' + m[1] + '»');
  const r = sh.getRange(m[2]);
  const last = sh.getLastRow();
  if (r.getRow() > last) return [];
  const rows = Math.min(r.getNumRows(), last - r.getRow() + 1);
  const vals = sh.getRange(r.getRow(), r.getColumn(), rows, r.getNumColumns()).getDisplayValues();
  let end = vals.length; while (end > 0 && vals[end - 1].every(v => v === '')) end--;
  return vals.slice(0, end).map(row => { let k = row.length; while (k > 0 && row[k - 1] === '') k--; return row.slice(0, k); });
}

function colors_() {
  const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
  return sh.getRange(1, 1, sh.getLastRow(), 1).getBackgrounds().map(r => r[0]);
}

// إداريات بصلاحية متابعة محدودة: ro = مشاهدة بس · sec = تكتب بهالقسم بس وبخانة اليوم
const FOLLOW_LIMIT = { 'سبا': { ro: true }, 'سلى': { sec: 'الاستوديو', anyDay: true } };
// شهد ومريم: نفس صلاحية المدير بالمتابعة، إلا حذف العميل
const FOLLOW_BOSS = ['شهد', 'مريم ادارة'];
const REC_MANSOUR = ['سبا', 'سلى']; // وصولات العملاء: المنصور بس
const fboss_ = (role, name) => role === 'admin' || FOLLOW_BOSS.indexOf(String(name || '').trim()) >= 0;
function secOfRow_(sh, row) {
  const first = lay_(sh).first, v = sh.getRange(first, 1, Math.max(1, row - first + 1), 5).getDisplayValues();
  for (let i = v.length - 1; i >= 0; i--) { const r = v[i]; if (!String(r[0]).trim() && !String(r[2]).trim() && String(r[4]).trim()) return String(r[4]).replace('ترويج', '').trim(); }
  return '';
}
function followGuard_(name, sh, row, day, today) {
  const L = FOLLOW_LIMIT[name]; if (!L) return;
  if (L.ro) throw new Error('المتابعة عندچ للمشاهدة بس');
  if (day !== today && !L.anyDay) throw new Error('تكدرين تكتبين بخانة اليوم (' + today + ') بس');
  if (L.sec && secOfRow_(sh, row) !== L.sec) throw new Error('تكدرين تكتبين بقسم ' + L.sec + ' بس');
}
function saveNote_(p, role, name) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row), day = Number(p.day);
    if (!(row >= lay_(sh).first) || !(day >= 1 && day <= 31)) throw new Error('بيانات ناقصة');
    // الموظفين يكتبون بخانة اليوم بس، والإداريين والمديرة بأي يوم
    const today = Number(Utilities.formatDate(new Date(), 'Asia/Baghdad', 'd'));
    if (role === 'staff' && day !== today) throw new Error('تكدر تكتب بخانة اليوم (' + today + ') بس');
    if (role === 'staff' && !followInfo_().current) throw new Error('المتابعة انتقلت لملف الشهر الجديد وبعده ما بدا. الكتابة ترجع من أول يوم بالشهر.');
    followGuard_(name, sh, row, day, today);
    const cur = sh.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(p.co || '') || cur[3].trim() !== String(p.ph || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    const cell = sh.getRange(row, dayCol_(sh, day));
    const old = String(cell.getDisplayValue() || '').trim();
    const val = old ? old + ' \\ ' + p.note : String(p.note || '');
    cell.setValue(val);
    let end = null, handed = false;
    if (/^تم تسليم الحساب/.test(String(p.note || ''))) { handRow_(sh, row, true); handed = true; }
    if (/^انتهاء اشتراك/.test(String(p.note || ''))) paintEnd_(sh, row, day); // انتهاء يدوي: الخانة حمرة مثل التلقائي
    if (/^أول يوم ترويج/.test(String(p.note || ''))) {
      const n = Number(p.days) || promoDays_(sh.getRange(row, 5).getDisplayValue());
      if (!(n >= 1 && n <= 400)) throw new Error('اكتب عدد أيام الاشتراك');
      end = markEnd_(sh, row, day, n);
    }
    return { value: val, end: end, handed: handed };
  } finally { lock.releaseLock(); }
}

// ---- أول يوم ترويج ← تاريخ انتهاء الاشتراك (مربع أحمر) ----
const END_TXT = 'انتهاء اشتراك', END_BG = '#E53935';
function promoDays_(w) {
  w = String(w || ''); const m = w.match(/(\d+)\s*(يوم|ايام|أيام|إيام)/); if (m) return Number(m[1]);
  if (/شهرين/.test(w)) return 60; const mm = w.match(/(\d+)\s*(شهر|اشهر|أشهر)/); if (mm) return Number(mm[1]) * 30; if (/شهر/.test(w)) return 30; return 0;
}
function markEnd_(sh, row, day, n, from) {
  const f = followInfo_(); const st = from || new Date(f.y, f.m - 1, day); const e = new Date(st.getTime() + n * 864e5);
  const em = e.getMonth() + 1, ed = e.getDate(), txt = em + '\\' + ed;
  sh.getRange(row, cols_(sh)).setValue("'" + txt);
  const same = e.getFullYear() === f.y && em === f.m;
  if (same) paintEnd_(sh, row, ed); else { const nk = Utilities.formatDate(e, 'Asia/Baghdad', 'yyyy-MM'); const id = cfg_()['follow:' + nk]; if (id) try { carryOne_(SpreadsheetApp.openById(id).getSheetByName(FOLLOW_TAB), sh.getRange(row, 1, 1, 4).getDisplayValues()[0], ed); } catch (x) {} }
  return { txt: txt, day: same ? ed : 0 };
}
function paintEnd_(sh, row, d) {
  const c = sh.getRange(row, dayCol_(sh, d)); const old = String(c.getDisplayValue() || '').trim();
  if (old.indexOf(END_TXT) < 0) c.setValue(old ? old + ' \\ ' + END_TXT : END_TXT);
  c.setBackground(END_BG).setFontColor('#ffffff').setFontWeight('bold');
}
function unpaintEnd_(sh, row, d) {
  const c = sh.getRange(row, dayCol_(sh, d)); const parts = String(c.getDisplayValue() || '').split(' \\ ').map(x => x.trim()).filter(x => x && x !== END_TXT);
  c.setValue(parts.join(' \\ ')).setBackground(null).setFontColor(null).setFontWeight(null);
}
// ---- أيام تعويض (المدير بس): من اليوم + N يوم، السطر يرجع أبيض وتاريخ الانتهاء يتمدد ----
const compSheet_ = () => hidden_('التعويضات', ['التاريخ', 'الشركة', 'الرقم', 'الأيام', 'السبب', 'الانتهاء الجديد', 'بواسطة']);
function followComp_(p, who) {
  const n = Math.round(Number(p.days)); if (!(n >= 1 && n <= 90)) throw new Error('اكتب عدد أيام من 1 لـ 90');
  const reason = String(p.reason || '').trim().slice(0, 150);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = findFollowRow_(sh, String(p.co || ''), String(p.ph || ''), Number(p.row)); if (!row) throw new Error('ما لكيت العميل بالمتابعة. حدّث الصفحة.');
    const now = new Date(), t0 = new Date(Utilities.formatDate(now, 'Asia/Baghdad', 'yyyy/MM/dd')); const f = followInfo_();
    const inMonth = t0.getFullYear() === f.y && t0.getMonth() + 1 === f.m, day = t0.getDate();
    // يرجع للون اللي جان عليه قبل الأحمر (إذا مو أحمر يبقى مثل ما هو)
    const bg0 = sh.getRange(row, 1).getBackground();
    if (isRedBg_(bg0)) sh.getRange(row, 1, 1, cols_(sh) - 1).setBackground(prevBgGet_(p.co, p.ph)).setFontColor(null).setFontWeight(null);
    const note = 'تعويض ' + n + ' ' + (n > 10 || n < 3 ? 'يوم' : 'أيام') + (reason ? ' (' + reason + ')' : '');
    if (inMonth) { const c = sh.getRange(row, dayCol_(sh, day)); const old = String(c.getDisplayValue() || '').trim(); c.setValue(old ? old + ' \\ ' + note : note); }
    const end = markEnd_(sh, row, day, n, t0);
    compSheet_().appendRow([now, String(p.co || ''), "'" + String(p.ph || ''), n, reason, end.txt, (who && who.name) || 'المدير']);
    return { end: end, note: note };
  } finally { lock.releaseLock(); }
}

// ================= نقل المتابعة للشهر الجديد (زر من 28 لحد 2) =================
const ymOf_ = (y, m) => y + '-' + String(m).padStart(2, '0');
function followIdFor_(ym) { return cfg_()['follow:' + ym] || (ym === '2026-12' ? FOLLOW_ID : ''); }
function rollState_() {
  const t = new Date(), d = Number(fmt_(t, 'd')), y = Number(fmt_(t, 'yyyy')), m = Number(fmt_(t, 'M'));
  let S, T; if (d >= 28) { S = { y: y, m: m }; T = m === 12 ? { y: y + 1, m: 1 } : { y: y, m: m + 1 }; }
  else if (d <= 2) { T = { y: y, m: m }; S = m === 1 ? { y: y - 1, m: 12 } : { y: y, m: m - 1 }; }
  else return { show: false };
  const sk = ymOf_(S.y, S.m), tk = ymOf_(T.y, T.m), done = cfg_()['roll:' + tk] || '';
  return { show: true, S: S, T: T, sk: sk, tk: tk, src: followIdFor_(sk), tgt: followIdFor_(tk), done: done, locked: !!done }; // بعد النقل البرنامج يشتغل على الملف الجديد، فإعادة النقل تنقفل حتى ما تمسح الجديد
}
function rollNotify_() {
  const st = rollState_(); if (!st.show || st.done || cfg_()['roll_n:' + st.tk]) return;
  cfgSet_('roll_n:' + st.tk, fmt_(new Date(), 'yyyy-MM-dd HH:mm'));
  notify_('boss', '📋 صار وقت تجهيز متابعة شهر ' + st.T.m + '. افتح «متابعة العملاء» واضغط «جهّز متابعة الشهر الجديد» (الأفضل آخر يوم بالليل).', '#clients');
}
// يقرا ملف الشهر الحالي ويقرر شنو ينتقل؛ do=true ينفّذ
function rollPlan_(doIt) {
  const st = rollState_(); if (!st.show) throw new Error('زر النقل يشتغل من يوم 28 لحد يوم 2 بس');
  if (!st.src) throw new Error('ما لكيت ملف متابعة شهر ' + st.S.m);
  if (doIt && st.locked) throw new Error('النقل صار سابقاً والبرنامج صار يشتغل على ملف الشهر الجديد. ما أعيده حتى ما ينمسح شغله.');
  const ps = SpreadsheetApp.openById(st.src).getSheetByName(FOLLOW_TAB); if (!ps) throw new Error('ما لكيت تبويب «متابعة» بملف شهر ' + st.S.m);
  const PL = lay_(ps), last = ps.getLastRow(); if (last < PL.first) throw new Error('ملف شهر ' + st.S.m + ' فارغ');
  const v = ps.getRange(PL.first, 1, last - PL.first + 1, PL.cols).getDisplayValues(), bg = ps.getRange(PL.first, 1, last - PL.first + 1, 1).getBackgrounds();
  const out = [], red = [], ends = [], cnt = {}; let sec = '';
  v.forEach((r, i) => {
    if (isHdr_(r)) { sec = String(r[4]).trim(); out.push({ hdr: sec, bg: bg[i][0] }); return; }
    if (!r.slice(0, 7).some(x => String(x).trim())) return;
    const days = r.slice(PL.d0 - 1, PL.d0 + 30); let lastEnd = 0, lastRen = 0, handed = false;
    days.forEach((x, k) => { const t = String(x); if (t.includes('تم تسليم الحساب')) handed = true; if (t.includes(END_TXT)) lastEnd = k + 1; if (t.includes('تجديد اشتراك')) lastRen = k + 1; });
    const b = String(bg[i][0] || '').toLowerCase(), who = { co: r[0], cl: r[2], sec: sec };
    if (handed) { red.push(Object.assign(who, { why: 'تم تسليم الحساب' })); return; }
    if (lastEnd > lastRen) { red.push(Object.assign(who, { why: 'منتهي اشتراكه بدون تجديد' })); return; }
    if (b === '#ff0000' || b === HAND_BG.toLowerCase()) { red.push(Object.assign(who, { why: 'سطره أحمر' })); return; }
    const e = String(r[PL.cols - 1] || '').trim().match(/^(\d+)\s*[\\\/]\s*(\d+)$/); const endDay = e && Number(e[1]) === st.T.m ? Number(e[2]) : 0;
    if (endDay) ends.push({ co: r[0] || r[2], day: endDay });
    out.push({ vals: r.slice(0, 7), bg: bg[i][0], endDay: endDay, exp: endDay ? r[PL.cols - 1] : '' }); cnt[sec] = (cnt[sec] || 0) + 1;
  });
  const plan = { S: st.S, T: st.T, done: st.done, locked: st.locked, hasTarget: !!st.tgt, total: out.filter(x => !x.hdr).length, bySec: Object.keys(cnt).map(k => ({ sec: k, n: cnt[k] })), red: red, ends: ends };
  if (!doIt) return plan;
  // الملف الهدف: الموجود والمربوط، وإلا ملف جديد بنفس الشكل ويتشارك ويه نفس الناس
  let tss, created = false, shared = '';
  if (st.tgt) tss = SpreadsheetApp.openById(st.tgt);
  else {
    tss = SpreadsheetApp.create(st.T.m + ' / ' + st.T.y); created = true; const sh0 = tss.getSheets()[0].setName(FOLLOW_TAB);
    if (sh0.getMaxColumns() < 39) sh0.insertColumnsAfter(sh0.getMaxColumns(), 39 - sh0.getMaxColumns());
    sh0.getRange(1, 1, 1, 39).setValues([['اسم الشركة', 'التحويل', 'اسم العميل', 'رقم العميل', 'نوع العمل', 'التاريخ', 'اسم الموضفة'].concat(Array.from({ length: 31 }, (_, k) => st.T.m + '-' + (k + 1)), ['تاريخ الانتهاء'])]).setFontWeight('bold');
    sh0.setFrozenRows(1); sh0.setFrozenColumns(7); try { sh0.setRightToLeft(true); } catch (e) {}
    try { const own = SpreadsheetApp.openById(st.src).getOwner(); const ow = own ? own.getEmail() : ''; const eds = SpreadsheetApp.openById(st.src).getEditors().map(u => u.getEmail()).filter(x => x && x !== ow); if (eds.length) tss.addEditors(eds); shared = eds.join('، '); } catch (e) { shared = 'ما قدرت أشاركه: ' + e.message; }
  }
  const ns = tss.getSheetByName(FOLLOW_TAB); if (!ns) throw new Error('ملف الشهر الجديد ما بيه تبويب «متابعة»');
  delete LAY_[tss.getId() + '|' + ns.getSheetId()]; const L = lay_(ns);
  const need = L.first - 1 + out.length + 5; if (ns.getMaxRows() < need) ns.insertRowsAfter(ns.getMaxRows(), need - ns.getMaxRows());
  if (ns.getMaxRows() >= L.first) ns.getRange(L.first, 1, ns.getMaxRows() - L.first + 1, ns.getMaxColumns()).clear();
  if (out.length) {
    const W = L.cols, vals = [], bgs = [], fcs = [], fws = [];
    out.forEach(o => {
      const row = Array(W).fill(''), b = Array(W).fill(o.bg || '#ffffff'), fc = Array(W).fill('#000000'), fw = Array(W).fill(o.hdr ? 'bold' : 'normal');
      if (o.hdr) row[4] = o.hdr; else { o.vals.forEach((x, k) => { row[k] = x; }); if (o.endDay) { const c = L.d0 - 1 + o.endDay - 1; row[c] = END_TXT; b[c] = END_BG; fc[c] = '#ffffff'; fw[c] = 'bold'; row[W - 1] = o.exp; } }
      vals.push(row); bgs.push(b); fcs.push(fc); fws.push(fw);
    });
    const rg = ns.getRange(L.first, 1, out.length, W); rg.setNumberFormat('@').setValues(vals); rg.setBackgrounds(bgs).setFontColors(fcs).setFontWeights(fws);
  }
  cfgSet_('follow:' + st.tk, tss.getId()); cfgSet_('roll:' + st.tk, fmt_(new Date(), 'yyyy-MM-dd HH:mm'));
  notify_('boss', '📋 تجهزت متابعة شهر ' + st.T.m + ': ' + plan.total + ' عميل انتقل، و' + red.length + ' أحمر ما انتقل.', '#clients');
  return Object.assign(plan, { did: true, created: created, shared: shared, url: tss.getUrl(), done: cfg_()['roll:' + st.tk] });
}
function carryOne_(ns, key, d) { // key = [co, br, cl, ph] من ملف الشهر السابق
  if (!ns) return; const v = ns.getRange(1, 1, ns.getLastRow(), 4).getDisplayValues();
  const i = v.findIndex((r, k) => k >= lay_(ns).first - 1 && r[0].trim() === key[0].trim() && r[3].trim() === key[3].trim() && (r[0].trim() || r[2].trim() === key[2].trim()));
  if (i >= 0) paintEnd_(ns, i + 1, d);
}
// لما ينربط ملف شهر جديد: انقل مربعات الانتهاء اللي تطيح بهالشهر من ملف الشهر السابق
function carryEnds_(key) {
  const [y, m] = key.split('-').map(Number); const pk = Utilities.formatDate(new Date(y, m - 2, 1), 'Asia/Baghdad', 'yyyy-MM');
  const pid = cfg_()['follow:' + pk] || (pk === '2026-12' ? FOLLOW_ID : ''); const nid = cfg_()['follow:' + key]; if (!pid || !nid) return 0;
  const ps = SpreadsheetApp.openById(pid).getSheetByName(FOLLOW_TAB), ns = SpreadsheetApp.openById(nid).getSheetByName(FOLLOW_TAB); if (!ps || !ns) return 0;
  const v = ps.getRange(1, 1, ps.getLastRow(), cols_(ps)).getDisplayValues(); let n = 0;
  const PL = lay_(ps); v.forEach((r, k) => { if (k < PL.first - 1) return; const e = String(r[PL.cols - 1] || '').trim().match(/^(\d+)\\(\d+)$/); if (!e || Number(e[1]) !== m) return;
    if (!r.slice(PL.d0 - 1, PL.d0 + 30).some(x => /أول يوم ترويج/.test(x))) return; carryOne_(ns, r.slice(0, 4), Number(e[2])); n++; });
  return n;
}

// حذف ملاحظة وحدة من خانة يوم
function delNote_(p, role, name) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row), day = Number(p.day), part = String(p.part || '').trim();
    if (!(row >= lay_(sh).first) || !(day >= 1 && day <= 31) || !part) throw new Error('بيانات ناقصة');
    const cur = sh.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(p.co || '') || cur[3].trim() !== String(p.ph || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    followGuard_(name, sh, row, day, Number(Utilities.formatDate(new Date(), 'Asia/Baghdad', 'd')));
    if (role === 'staff') {
      const today = Number(Utilities.formatDate(new Date(), 'Asia/Baghdad', 'd'));
      if (day !== today) throw new Error('تكدر تحذف من خانة اليوم بس');
    }
    const cell = sh.getRange(row, dayCol_(sh, day));
    const parts = String(cell.getDisplayValue() || '').split(/\s*\\\s*/).map(x => x.trim()).filter(Boolean);
    const i = parts.indexOf(part); if (i < 0) throw new Error('هالملاحظة ما موجودة، حدّث الصفحة');
    if (/^تجديد اشتراك/.test(part) && role !== 'admin' && role !== 'manager') throw new Error('«تجديد اشتراك» ما ينحذف إلا من المدير');
    parts.splice(i, 1); const val = parts.join(' \\ '); cell.setValue(val);
    if (part === END_TXT) cell.setBackground(null).setFontColor(null).setFontWeight(null);
    if (/^تجديد اشتراك/.test(part)) try { paintRowEnds_(sh, row); } catch (e) {}
    let unhanded = false;
    if (/^تم تسليم الحساب/.test(part)) { const all = sh.getRange(row, lay_(sh).d0, 1, 31).getDisplayValues()[0]; if (!all.some(v => /تم تسليم الحساب/.test(v))) { handRow_(sh, row, false); unhanded = true; } }
    let clearedEnd = false;
    if (/^أول يوم ترويج/.test(part)) {
      const e = String(sh.getRange(row, cols_(sh)).getDisplayValue() || '').trim().match(/^(\d+)\\(\d+)$/);
      const f = followInfo_();
      if (e && Number(e[1]) === f.m) unpaintEnd_(sh, row, Number(e[2]));
      sh.getRange(row, cols_(sh)).clearContent(); clearedEnd = true;
    }
    return { value: val, clearedEnd: clearedEnd, unhanded: unhanded };
  } finally { lock.releaseLock(); }
}


// ---- توزيع الخدمات على أقسام شيت المتابعة ----
const PROMO_RE = /ترويج/;
const STUDIO_RE = /هويه|محتوى|محتوي|كتابة|كتابه|سكربت|سكريبت|تصميم|تصاميم|مونتاج|مودل|اعلان|إعلان|فيديو|تصوير|شعار|لوكو|لوجو|لوغو|غلاف|هوية|ستوديو|استوديو|بوست|ريلز/;
const PROG_RE = /تأكيد|تاكيد|مصادق|حافظ|نشاط تجاري|ايميل|إيميل|بريد|انشاء منص|إنشاء منص|اعداد منص|إعداد منص|تسجيل اسم|علامة تجاري|تنزيل تطبيق|برمج|بيكسل|بكسل|موقع|ويب|تطبيق|متجر|دومين|استضافة|بوت|تفعيل|براند|اخلاء|إخلاء|تطوير|حساب|حسابات|استرجاع|توثيق|علامة زرقاء|شارة|ربط|بزنس|بيزنس|سيرفر/;
const PROMOTERS_ = (staff) => !/^(برمجة|الاستوديو|تصميم)$/.test(String(staff || '').trim());
function deptOf_(w, staff) {
  if (PROMO_RE.test(w)) return 'promo';
  if (/فحص\s*منص/.test(w)) { const st0 = String(staff || '').trim(); return st0 === 'برمجة' ? 'prog' : st0 === 'الاستوديو' ? 'studio' : 'promo'; } // فحص المنصة بقسم الموظفة، حتى الاشتراك يتعدل على نفس السطر
  if (PROG_RE.test(w)) return 'prog';   // البرمجة قبل الاستوديو: «تصميم موقع» برمجة
  if (STUDIO_RE.test(w)) return 'studio';
  const st = String(staff || '').trim();
  return st === 'برمجة' ? 'prog' : (st === 'الاستوديو' || st === 'تصميم') ? 'studio' : 'promo';
}
function splitWork_(d) {
  const g = { promo: [], prog: [], studio: [] };
  const its = (d.items && d.items.length) ? d.items : [{ work: d.work }];
  its.forEach(it => {
    const w = String(it.work || '').trim(); if (!w) return;
    const q = Number(it.qty) || 0;
    g[deptOf_(w, d.staff)].push(w + (q ? ' ' + q + (it.unit ? '' : ' ايام') : ''));
  });
  return g;
}
const isHdr_ = r => !String(r[0]).trim() && !String(r[2]).trim() && String(r[4]).trim();
function hdrDept_(t) { t = String(t); return t.includes('الاستوديو') ? 'studio' : t.includes('البرمجة') ? 'prog' : t.includes('ترويج') ? 'promo' : ''; }
function deptStaff_(dept, staff) { return dept === 'prog' ? 'برمجة' : dept === 'studio' ? 'الاستوديو' : staff; }
function addFollowRow_(fs, dept, staff, vals, color) {
  const rows = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
  const h = rows.findIndex(r => isHdr_(r) && hdrDept_(r[4]) === dept && (dept !== 'promo' || r[4].includes(staff)));
  const name = dept === 'promo' ? staff + ' ترويج' : dept === 'prog' ? 'البرمجة' : 'الاستوديو';
  if (h < 0) throw new Error('ما لكيت قسم «' + name + '» بشيت المتابعة');
  let last = h;
  for (let k = h + 1; k < rows.length; k++) { if (isHdr_(rows[k])) break; if (rows[k].slice(0, 7).some(v => String(v).trim())) last = k; }
  const newRow = last + 2;
  if (last + 1 >= fs.getMaxRows()) fs.insertRowsAfter(fs.getMaxRows(), 1); else fs.insertRowAfter(last + 1);
  fs.getRange(newRow, 1, 1, 7).setValues([vals]);
  fs.getRange(newRow, 1, 1, cols_(fs)).setBackground(color);
  return 'المتابعة ← قسم ' + name + '، سطر ' + newRow;
}

// أعمدة مبالغ الأقسام الثلاثة (D، J، P): أي مجموع بسطر المجموع (والسطر اللي تحته) ينتهي قبل سطر المجموع يتمدد لحد آخر سطر
function fixSums_(tab, first, footRow) {
  const amt = Object.keys(BLOCKS).map(k => tab.getRange(1, BLOCKS[k].col + 2).getA1Notation().replace(/\d+/g, ''));
  const W = tab.getLastColumn(), end = footRow - 1;
  tab.getRange(footRow, 1, 2, W).getFormulas().forEach((row, r) => row.forEach((f, k) => {
    if (!f) return; const g = f.replace(/([A-Z]+)(\d+):\1(\d+)/g, (m, c, a, z) => (amt.indexOf(c) >= 0 && Number(z) >= first && Number(z) < end) ? c + a + ':' + c + end : m);
    if (g !== f) tab.getRange(footRow + r, k + 1).setFormula(g);
  }));
}
function saveReceipt_(d, role) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    // المدير يختار وين ينزل الوصل، والباقي ينزل بالثلاثة
    const T = (role === 'admin' || role === 'manager') && d.to ? { money: !!d.to.money, follow: !!d.to.follow, debt: !!d.to.debt } : { money: true, follow: true, debt: true };
    if (role !== 'admin' && role !== 'manager' && locks_().fol) { T.follow = false; d.followRow = 0; } // المتابعة مقفولة: الوصل ينحفظ بالفلوس بس
    if (!T.money && !T.follow && !T.debt) throw new Error('اختار شيت واحد على الأقل حتى ينزل بيه الوصل. ما انحفظ شي.');
    const parts = String(d.iso || '').split('-').map(Number);
    if (parts.length !== 3) throw new Error('التاريخ غلط');
    const date = new Date(parts[0], parts[1] - 1, parts[2]);
    const month = parts[1];
    const b = BLOCKS[d.transfer]; if (!b) throw new Error('نوع التحويل غير معروف');
    const done = []; const U = { followNew: [] }; // سجل التراجع (لإلغاء الوصل)
    const groups = (d.pay && d.pay.rows && d.pay.rows.length) ? null : splitWork_(d);
    const CHECK_RE = /فحص\s*منص/;
    const its = (d.items && d.items.length) ? d.items.filter(x => String(x.work || '').trim()) : [];
    const checkOnly = !!groups && its.length > 0 && its.every(x => CHECK_RE.test(x.work)) && !(Number(d.paidK) > 0);
    if (groups && groups.promo.length && !PROMOTERS_(d.staff)) throw new Error('الوصل بيه ترويج، اختار موظفة الترويج المسؤولة بدال «' + d.staff + '». ما انحفظ شي.');

    // منع تكرار نفس الوصل (ضغطة حفظ مكررة)
    try {
      const lg = logSheet_(logYearOf_(d.iso));
      if (lg && lg.getLastRow() > 1) {
        const n = Math.min(40, lg.getLastRow() - 1); const recent = lg.getRange(lg.getLastRow() - n + 1, 1, n, 16).getValues();
        const now = Date.now(); const br = (BLOCKS[d.transfer] || {}).short || '';
        const dup = recent.find(r => now - new Date(r[0]).getTime() < 15 * 60000 && String(r[2]) === String(d.iso) && r[3] === br
          && String(r[4]).trim() === String(d.client || '').trim() && String(r[5]).trim() === String(d.company || '').trim()
          && Number(r[11]) === (Number(d.paid) || 0) && String(r[7]) === String(d.work || ''));
        if (dup) throw new Error('هذا الوصل نفسه انحفظ قبل شوي (رقم ' + dup[1] + '). ما انحفظ مرة ثانية.');
      }
    } catch (e) { if (String(e.message || e).indexOf('انحفظ قبل شوي') >= 0) throw e; }

    // تأكد من سطر العميل المشترك قبل ما نكتب أي شي
    if (d.followRow) {
      const cur = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB).getRange(Number(d.followRow), 1, 1, 4).getDisplayValues()[0];
      if (cur[0].trim() !== String(d.followCo || '') || cur[3].trim() !== String(d.followPh || '')) throw new Error('سطر العميل بشيت المتابعة تحرّك. حدّث الصفحة واختار العميل مرة ثانية. ما انحفظ شي.');
    }

    // 1) خاص جدا ← تبويب الشهر (فحص المنصة المجاني ما ينكتب بالفلوس)
    let no = checkOnly ? 'فحص' : 'خ-' + Utilities.formatDate(new Date(), 'Asia/Baghdad', 'MMddHHmmss'); // رقم داخلي مخفي
    if (!checkOnly && T.money) {
    let pm = month, py = parts[0];
    if (parts[2] >= 28) { pm++; if (pm > 12) { pm = 1; py++; } }
    const moneyId = py === MONEY_YEAR ? MONEY_ID : (py === MONEY_YEAR + 1 ? moneyNextId_() : '');
    if (!moneyId) throw new Error('ملف خاص جدا لسنة ' + py + ' مو مضبوط بالخادم. ما انحفظ شي.');
    const ss = SpreadsheetApp.openById(moneyId);
    const tab = ss.getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + pm);
    if (!tab) throw new Error('ما لكيت تبويب «شهر ' + pm + '» بملف خاص جدا');
    const first = 3, count = tab.getMaxRows() - first + 1;
    const block = tab.getRange(first, b.col, count, 3).getDisplayValues();
    const seqs = tab.getRange(first, 1, count, 1).getDisplayValues();
    let foot = block.findIndex(r => /المجموع/.test(r[0])); // سطر «المجموع الكلي» بأسفل التبويب
    let i = block.findIndex((r, k) => (foot < 0 || k < foot) && r[0].trim() === '' && r[2].trim() === '');
    if (i < 0) { // امتلى: نضيف 20 سطر فوق المجموع بنفس تنسيق السطر اللي فوكها
      if (foot < 0) throw new Error('ما بقى سطر فارغ بالقسم');
      const ADD = 20, last = first + foot - 1; tab.insertRowsAfter(last, ADD);
      const W = tab.getMaxColumns();
      tab.getRange(last, 1, 1, W).copyTo(tab.getRange(last + 1, 1, ADD, W), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      i = foot; foot += ADD;
    }
    if (foot >= 0) fixSums_(tab, first, first + foot); // المجاميع لازم تشمل كل الأسطر لحد سطر المجموع
    const rowNo = first + i;
    tab.getRange(rowNo, b.col, 1, 3).setValues([[d.client || d.company, date, Number(d.paidK) || 0]]);
    U.money = { id: moneyId, tab: tab.getName(), row: rowNo, col: b.col, name: String(d.client || d.company) };
    no = b.pre + '-' + (String(seqs[i][0]).trim() || (i + 1));
    done.push('خاص جدا ← ' + tab.getName() + '، سطر ' + rowNo);
    }

    // تسديد مديونية: ننقص من شيت ادارة مهام، ونلوّن، وننهي
    if (d.pay && d.pay.rows && d.pay.rows.length) {
      if (T.debt) done.push.apply(done, payDebt_(d, U));
      logReceipt_(d, no, 'تسديد', U);
      notifyReceipt_(d, 'تسديد');
      return { no: no, done: done };
    }

    // 2) المتابعة: كل خدمة لقسمها (ترويج ← قسم الموظفة، برمجة ← البرمجة، تصميم ومونتاج ومودل وإعلانات ← الاستوديو)
    const color = (checkOnly || Number(d.rest) > 0) ? COLOR_OWE : COLOR_OK; // فحص منصة مجاني = أصفر
    const dt = month + '\\' + parts[2];
    if (T.follow && d.followRow) {
      const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
      const row = Number(d.followRow);
      const above = fs.getRange(1, 1, row, 8).getDisplayValues();
      let own = 'promo'; for (let k = row - 2; k >= 0; k--) if (isHdr_(above[k])) { own = hdrDept_(above[k][4]) || 'promo'; break; }
      const mine = groups[own], rest = ['promo', 'prog', 'studio'].filter(x => x !== own && groups[x].length);
      if (mine.length || !rest.length) {
        U.followUpd = { row: row, co: String(d.followCo || ''), ph: String(d.phone || ''), prev: fs.getRange(row, 2, 1, 6).getValues()[0], prevBg: fs.getRange(row, 1).getBackground(), dayCol: dayCol_(fs, parts[2]), prevDay: fs.getRange(row, dayCol_(fs, parts[2])).getValue() };
        const oldWork = String(fs.getRange(row, 5).getDisplayValue() || '').trim();
        const newWork = mine.join(' + ');
        // إذا الوصل بيه ترويج جديد: الترويج القديم ينشال من نوع العمل، والباقي (تصميم، حساب…) يظل
        const keep = PROMO_RE.test(newWork) ? oldWork.split(/\s*\+\s*/).filter(x => x && !PROMO_RE.test(x)).join(' + ') : oldWork;
        const work = !newWork ? oldWork : (keep ? keep + ' + ' + newWork : newWork);
        fs.getRange(row, 2, 1, 6).setValues([[b.short, d.client, d.phone, work, dt, deptStaff_(own, d.staff)]]);
        fs.getRange(row, 1, 1, cols_(fs)).setBackground(color);
        let note = '';
        const fi = followInfo_(), sameM = fi.y === parts[0] && fi.m === parts[1]; // بعد النقل المبكر: ملف الشهر الجاي ما بيه أيام هالشهر، فما نكتب بخانة يوم غلط
        if (mine.length && sameM) {
          // أي تعديل على نوع العمل ينكتب بخانة اليوم: ترويج = تجديد اشتراك، غيره = تعديل
          const tag = own === 'promo' ? 'تجديد اشتراك' : 'تعديل: ' + mine.join(' + ');
          const cell = fs.getRange(row, dayCol_(fs, parts[2]));
          const old = String(cell.getDisplayValue() || '').trim();
          if (own === 'promo') { renewRow_(fs, row, parts[2], tag, old, cell, U.followUpd); const nr = moveToSecEnd_(fs, row); if (nr !== row) { U.followUpd.row = nr; U.followUpd.moved = row; } }
          else cell.setValue(old ? old + ' \\ ' + tag : tag);
          note = ' + «' + tag + '» بيوم ' + month + '-' + parts[2];
        }
        done.push('المتابعة ← تحديث سطر العميل ' + row + note);
      }
      rest.forEach(dep => { const v = [d.company || d.client, b.short, d.client, d.phone, groups[dep].join(' + '), dt, deptStaff_(dep, d.staff)]; done.push(addFollowRow_(fs, dep, d.staff, v, color)); U.followNew.push(v.slice(0, 5)); });
    } else if (T.follow && d.toFollow) {
      const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
      ['promo', 'prog', 'studio'].filter(x => groups[x].length).forEach(dep => { const v = [d.company || d.client, b.short, d.client, d.phone, groups[dep].join(' + '), dt, deptStaff_(dep, d.staff)];
        done.push(addFollowRow_(fs, dep, d.staff, v, color)); U.followNew.push(v.slice(0, 5)); });
    }

    // 3) المديونية ← إذا أكو متبقي
    if (T.debt && Number(d.rest) > 0) {
      const ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB);
      const vals = ds.getRange(1, 1, ds.getMaxRows(), 5).getDisplayValues();
      let lastD = 0; vals.forEach((r, k) => { if (r.some(v => v.trim())) lastD = k + 1; });
      const dr = lastD + 1;
      const restTxt = Math.round(Number(d.rest)).toLocaleString('en-US').replace(/,/g, '.');
      ds.getRange(dr, 1, 1, 5).setValues([[d.company, b.short, d.client, restTxt, ['وصل ' + no, month + '/' + parts[2], d.work, d.staff].filter(String).join(' · ')]]);
      ds.getRange(dr, 1, 1, 5).setBackground(COLOR_OWE);
      U.debt = { row: dr, co: String(d.company || ''), cl: String(d.client || '') };
      done.push('المديونية ← سطر ' + dr);
    }
    logReceipt_(d, no, checkOnly ? 'فحص' : (d.followRow ? 'قديم' : 'جديد'), U);
    notifyReceipt_(d, checkOnly ? 'فحص' : (d.followRow ? 'قديم' : 'جديد'));
    return { no: no, done: done };
  } finally { lock.releaseLock(); }
}

// ---------- أرشفة الوصولات (ملف جديد ينسوى وحده أول مرة) ----------
const C_HEAD = ['رمز العميل', 'اسم الشركة', 'اسم العميل', 'رقم العميل', 'التحويل', 'أول وصل', 'آخر وصل', 'عدد الوصولات', 'مجموع المبالغ', 'مجموع الواصل', 'مجموع المتبقي', 'آخر موظفة'];
const R_HEAD = ['رقم الوصل', 'التاريخ', 'رمز العميل', 'اسم الشركة', 'اسم العميل', 'رقم العميل', 'التحويل', 'الموظفة', 'الخدمات', 'المجموع', 'الواصل', 'المتبقي', 'نوع العميل', 'وقت التسجيل', 'تفاصيل (لا تعدلها)'];
function archive_() {
  const props = PropertiesService.getScriptProperties();
  let id = props.getProperty('ARCH_ID'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('ارشفة الوصولات');
    const c = ss.getSheets()[0]; c.setName('العملاء');
    c.getRange(1, 1, 1, C_HEAD.length).setValues([C_HEAD]).setFontWeight('bold').setBackground('#2B2137').setFontColor('#ffffff');
    c.setFrozenRows(1); c.setRightToLeft(true);
    const r = ss.insertSheet('الوصولات');
    r.getRange(1, 1, 1, R_HEAD.length).setValues([R_HEAD]).setFontWeight('bold').setBackground('#B05E2D').setFontColor('#ffffff');
    r.setFrozenRows(1); r.setRightToLeft(true); r.hideColumns(15);
    props.setProperty('ARCH_ID', ss.getId());
  }
  return ss;
}
function normPh_(p) { let t = String(p || '').replace(/\D/g, ''); if (t.indexOf('964') === 0) t = t.slice(3); return t.replace(/^0+/, ''); }
function archiveSave_(d, no, date) {
  const ss = archive_(), cs = ss.getSheetByName('العملاء'), rs = ss.getSheetByName('الوصولات');
  const ph = normPh_(d.phone), key = (String(d.company || '') + '|' + String(d.client || '')).trim();
  const data = cs.getLastRow() > 1 ? cs.getRange(2, 1, cs.getLastRow() - 1, C_HEAD.length).getValues() : [];
  let idx = data.findIndex(r => (ph && normPh_(r[3]) === ph) || (!ph && (String(r[1]) + '|' + String(r[2])).trim() === key));
  const total = Number(d.total) || 0, paid = Number(d.paid) || 0, rest = Number(d.rest) || 0;
  let cid;
  if (idx < 0) {
    const n = data.length + 1; cid = 'C-' + ('000' + n).slice(-4);
    cs.appendRow([cid, d.company, d.client, ph ? '0' + ph : '', BLOCKS[d.transfer].short, date, date, 1, total, paid, rest, d.staff]);
  } else {
    const r = data[idx]; cid = r[0];
    cs.getRange(idx + 2, 2, 1, 11).setValues([[d.company || r[1], d.client || r[2], ph ? '0' + ph : r[3], BLOCKS[d.transfer].short, r[5] || date, date,
      (Number(r[7]) || 0) + 1, (Number(r[8]) || 0) + total, (Number(r[9]) || 0) + paid, (Number(r[10]) || 0) + rest, d.staff]]);
  }
  rs.appendRow([no, date, cid, d.company, d.client, ph ? '0' + ph : '', BLOCKS[d.transfer].short, d.staff, d.work, total, paid, rest,
    d.followRow ? 'مشترك' : 'جديد', new Date(), JSON.stringify({ items: d.items || [], transfer: d.transfer })]);
  return cid;
}
function archiveSearch_(q) {
  q = String(q || '').trim(); if (!q) return [];
  const cs = archive_().getSheetByName('العملاء'); if (cs.getLastRow() < 2) return [];
  const qp = normPh_(q);
  return cs.getRange(2, 1, cs.getLastRow() - 1, C_HEAD.length).getDisplayValues()
    .filter(r => r.slice(0, 4).join(' ').indexOf(q) >= 0 || (qp.length >= 4 && normPh_(r[3]).indexOf(qp) >= 0))
    .slice(0, 30).map(r => ({ id: r[0], co: r[1], cl: r[2], ph: r[3], br: r[4], first: r[5], last: r[6], n: r[7], total: r[8], paid: r[9], rest: r[10], staff: r[11] }));
}
function archiveClient_(id) {
  const ss = archive_(), cs = ss.getSheetByName('العملاء'), rs = ss.getSheetByName('الوصولات');
  const c = cs.getLastRow() > 1 ? cs.getRange(2, 1, cs.getLastRow() - 1, C_HEAD.length).getDisplayValues().find(r => r[0] === id) : null;
  if (!c) throw new Error('ما لكيت ملف العميل');
  const rec = rs.getLastRow() > 1 ? rs.getRange(2, 1, rs.getLastRow() - 1, R_HEAD.length).getDisplayValues().filter(r => r[2] === id) : [];
  return {
    client: { id: c[0], co: c[1], cl: c[2], ph: c[3], br: c[4], first: c[5], last: c[6], n: c[7], total: c[8], paid: c[9], rest: c[10], staff: c[11] },
    receipts: rec.reverse().map(r => { let x = {}; try { x = JSON.parse(r[14] || '{}'); } catch (e) {}
      return { no: r[0], date: r[1], co: r[3], cl: r[4], ph: r[5], br: r[6], staff: r[7], work: r[8], total: r[9], paid: r[10], rest: r[11], kind: r[12], items: x.items || [], transfer: x.transfer || '' }; })
  };
}


// ---------- تسديد المديونية ----------
function payDebt_(d, U) {
  if (U) U.pay = [];
  const out = [], ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB);
  let left = Math.round(Number(d.paid) || 0), remainAll = 0; const dels = [];
  d.pay.rows.forEach(r => {
    const row = Number(r.row);
    const cur = ds.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(r.co || '').trim() || cur[2].trim() !== String(r.cl || '').trim()) { out.push('سطر المديونية ' + row + ' تحرّك، ما انلمس'); remainAll += Number(r.iqd) || 0; return; }
    if (U) U.pay.push({ row: row, co: cur[0].trim(), cl: cur[2].trim(), prev: cur[3], prevBg: ds.getRange(row, 1).getBackground() });
    const owed = Math.round(Number(r.iqd) || 0);
    const pay = Math.min(left, owed); left -= pay;
    const rem = owed - pay; remainAll += rem;
    if (rem <= 0) {
      dels.push(row); // سدد كامل: السطر ينحذف بالكامل (بعد اللوب، من الأسفل للأعلى)
      out.push('المديونية ← سطر ' + row + ' انسدد وانحذف');
    } else if (pay > 0) {
      ds.getRange(row, 4).setValue(rem.toLocaleString('en-US').replace(/,/g, '.'));
      ds.getRange(row, 1, 1, 5).setBackground(COLOR_OWE);
      out.push('المديونية ← سطر ' + row + ' بقى عليه ' + rem.toLocaleString('en-US') + ' د.ع');
    }
  });
  if (dels.length) {
    const W = Math.max(5, ds.getLastColumn());
    dels.sort((a, b) => b - a).forEach(row => {
      if (U) { const x = U.pay.find(y => y.row === row); if (x) { x.del = true; x.vals = ds.getRange(row, 1, 1, W).getValues()[0].map(v => v instanceof Date ? v.toISOString() : v); x.bgs = ds.getRange(row, 1, 1, W).getBackgrounds()[0]; } }
      ds.deleteRow(row);
    });
  }
  if (d.followRow) {
    const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    if (U) U.payFollow = { row: Number(d.followRow), co: String(d.followCo || ''), ph: String(d.followPh || ''), prevBg: fs.getRange(Number(d.followRow), 1).getBackground() };
    fs.getRange(Number(d.followRow), 1, 1, cols_(fs)).setBackground(remainAll > 0 ? COLOR_OWE : COLOR_OK);
    if (remainAll <= 0) { // سدد كلشي: كل سطور نفس العميل الصفرة بالمتابعة (ترويج، برمجة، استوديو) تصير بيضة
      const co0 = String(d.followCo || '').trim(), ph0 = String(d.followPh || '').trim();
      if (co0 && ph0) {
        const v = fs.getRange(1, 1, fs.getLastRow(), 4).getDisplayValues(), bg = fs.getRange(1, 1, fs.getLastRow(), 1).getBackgrounds();
        v.forEach((r, k) => { const row = k + 1; if (row === Number(d.followRow) || r[0].trim() !== co0 || r[3].trim() !== ph0 || String(bg[k][0]).toLowerCase() !== COLOR_OWE) return;
          fs.getRange(row, 1, 1, cols_(fs)).setBackground(COLOR_OK); if (U) (U.payFollow.more = U.payFollow.more || []).push(row); out.push('المتابعة ← سطر ' + row + ' (نفس العميل) صار أبيض'); });
      }
    }
    out.push('المتابعة ← سطر العميل صار ' + (remainAll > 0 ? 'أصفر (بقى عليه ' + remainAll.toLocaleString('en-US') + ')' : 'أبيض'));
  }
  return out;
}

// ---------- ادارة المهام: أي سطر مبلغه صفر ينحذف بالكامل (يشتغل وحده بالخلفية) ----------
// السطر ينحفظ قبل الحذف بتبويب مخفي «سطور مسددة محذوفة» حتى يرجع إذا انحذف بالغلط
function debtZeroClean_(force) {
  const c = CacheService.getScriptCache(); if (!force && c.get('qaf_debt0')) return 0; c.put('qaf_debt0', '1', 900);
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return 0;
  try {
    const ss = SpreadsheetApp.openById(DEBT_ID), ds = ss.getSheetByName(DEBT_TAB); if (!ds) return 0;
    const last = ds.getLastRow(); if (last < 3) return 0;
    const vals = ds.getRange(1, 1, last, 5).getDisplayValues(), zero = /^0+([.,]0+)*\s*\$?$/;
    const rows = [];
    vals.forEach((r, k) => { if (k >= 2 && zero.test(String(r[3]).trim()) && (r[0].trim() || r[2].trim())) rows.push(k + 1); });
    if (!rows.length) return 0;
    let lg = ss.getSheetByName('سطور مسددة محذوفة');
    if (!lg) { lg = ss.insertSheet('سطور مسددة محذوفة'); lg.appendRow(['وقت الحذف', 'سطر', 'اسم الشركة', 'الفرع', 'اسم العميل', 'المبلغ', 'ملاحظة']); lg.hideSheet(); }
    const now = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
    lg.getRange(lg.getLastRow() + 1, 1, rows.length, 7).setValues(rows.map(n => [now, n].concat(vals[n - 1])));
    rows.sort((a, b) => b - a).forEach(n => ds.deleteRow(n));
    return rows.length;
  } finally { lock.releaseLock(); }
}

// ================= أشرطة الرواتب (للإدارة بس) =================
// كل موظف: ملف شريطه + اسمه بقسم الرواتب بخاص جدا (العمود K)
const STAFF = [
  { n: 'ايلاف',        dept: 'الإدارة',      id: '1kMyshPGmAmSgj9GQVgKWLTYzS0e5cpn5ydPdKfk2x7Q', base: 1000, k: 'ايلاف' },
  { n: 'شهد',          dept: 'الترويج',      id: '12zjGmqUAA0qsRT-OjgxvM7lR9xzNqncdwJ1UwHd8ssA', base: 700, k: 'شهد مبيعات' },
  { n: 'مينا',          dept: 'الترويج',      id: '1OArVQjmJ3Fk4S8w8MvyJKftl44NpCZ_Km3ZStdHKT_8', base: 500, k: 'مينا' },
  { n: 'هدير',          dept: 'الترويج',      id: '1DIv-5SqqEjpSFdX0zufdZICovo4wwjO7rdQpOnn7a1k', base: 500, k: 'هدير' },
  { n: 'زهراء محمد',    dept: 'الترويج',      id: '17wQQuZdK1YQSw0ODJYEUekSbXlKl483kGYKili5vyuE', base: 600, k: 'زهراء قاسم' },
  { n: 'نور كريم',      dept: 'الترويج',      id: '1WdwDD8ljLIHQSsizHMG_P5-1G6pnLyZ6IBHts99otkw', base: 600, k: 'نور كريم' },
  { n: 'زينب',          dept: 'الترويج',      id: '1b8Enm-UN1uhBnINF4jM_F5qY4GRkcCniPE2LcZN_7mM', base: 500, k: 'زينب' },
  { n: 'تبارك',         dept: 'الترويج',      id: '1N2RJwEVgK4Sc3lLPUTPsCaNS_MwziU3RlnGfXmOYlYI', base: 500, k: 'تبارك' },
  { n: 'مريم ادارة',    dept: 'الكول سنتر',   id: '1zkk5s4ej4Gl4eR6_s-9LFVEoKb0B8nc-dDibH0c8Lug', base: 600, k: 'مريم' },
  { n: 'كاني',          dept: 'الكول سنتر',   id: '1Fo3NCcsWrDYBATiAi4IZwNeBY-MVKJkn_fc6nnL5yjQ', base: 350, k: 'كاني' },
  { n: 'رغد',           dept: 'الكول سنتر',   id: '1tUdgNdHCnavxKnqwB4HN_JoG9Iqpkn7bDSmMhH_eDso', base: 350, k: 'رغد' },
  { n: 'انور',          dept: 'الاستوديو',    id: '1Rp-AAH7y7YPbP24_wB3O8DHjEcCkRYgogOXpmN8DzXQ', base: 600, k: 'انور' },
  { n: 'مريم مودل',     dept: 'الاستوديو',    id: '1y8IjhqbS2VxwStQH55qweLUIh7EkYca_eWyA4otku5k', base: 600, k: 'مودل' },
  { n: 'سجاد',          dept: 'الاستوديو',    id: '1MMFqIfRvjODErPHtNnzBDlXwkJsav0wOBqHWQxXCOzg', base: 1000, k: 'سجاد' },
  { n: 'سبا ادارة',     dept: 'المنصور',      id: '1QUeYNr8P2UOjH1hwyHm7QPw3wF-U5B7xVRL9Fz_JhU4', base: 1000, k: 'سبا ادارة' },
  { n: 'سلى مبيعات',    dept: 'المنصور',      id: '1OtpV6KyLU9Dcb3a7DWbM_hIV8JfHR_8sfu39dq4JuT4', base: 600, k: 'سلى مبيعات' }
];
const DED_RE = /غياب|تأخير|تاخير|خصم|سلف|عقوب/;
const num_ = (v) => { const t = String(v == null ? '' : v).replace(/[٬,\s]/g, '').replace(/٫/g, '.').replace(/[^\d.\-]/g, ''); const n = parseFloat(t); return isNaN(n) ? 0 : n; };
const tabMonth_ = (name) => { const m = String(name).match(/\d+/); return m ? Number(m[0]) : 0; };

// تبويب الشهر بملف الموظف: آخر تبويب بهالرقم، ولازم يجي بعد آخر تبويب للشهر اللي قبله
function slipTab_(ss, month, create) {
  const sh = ss.getSheets(); let at = -1, prev = -1; const pm = month === 1 ? 12 : month - 1;
  sh.forEach((s, i) => { const m = tabMonth_(s.getName()); if (m === month) at = i; if (m === pm) prev = i; });
  if (at >= 0 && at > prev) return sh[at];
  // ماكو تبويب لهالشهر: نسوي واحد من الشهر القبله (بس للشهر الحالي أو اللي قبله، مو للمستقبل)
  const cm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')).m; // الشهر المالي (من 28 إلى 27)
  if (create === false || prev < 0 || (month !== cm && month !== (cm === 1 ? 12 : cm - 1))) return null;
  const src = sh[prev];
  const t = src.copyTo(ss); t.setName(uniqueTab_(ss, 'شهر ' + month)); ss.setActiveSheet(t); ss.moveActiveSheet(ss.getSheets().length);
  try {
    const r = readSlip_(t, 0);
    r.items.forEach(it => t.getRange(it.row, 2, 1, 5).clearContent()); // نمسح المكافآت والخصومات بس، وأسطر المعلومات تبقى
    if (r.adjRow) t.getRange(r.adjRow, 4).clearContent();
    t.getRange(r.netRow, 4).setValue(r.base || '');
  } catch (e) {}
  return t;
}
// الشريط امتلى: نضيف 5 أسطر فارغة قبل «المجموع الكلي للراتب» بنفس تنسيق آخر سطر، ونكمل الترقيم بعمود «ت»
function slipGrow_(tab, s) {
  const r = readSlip_(tab, s.base); if (r.free) return r;
  const ADD = 5, last = r.totRow - 1; tab.insertRowsAfter(last, ADD);
  const W = Math.max(6, tab.getLastColumn());
  tab.getRange(last, 1, 1, W).copyTo(tab.getRange(last + 1, 1, ADD, W), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  const n0 = Number(String(tab.getRange(last, 1).getDisplayValue()).replace(/\D/g, '')) || 0;
  if (n0) tab.getRange(last + 1, 1, ADD, 1).setValues(Array.from({ length: ADD }, (_, k) => [n0 + k + 1]));
  SpreadsheetApp.flush(); return readSlip_(tab, s.base);
}
function uniqueTab_(ss, name) { let n = name, k = 2; while (ss.getSheetByName(n)) n = name + ' (' + (k++) + ')'; return n; }
function readSlip_(tab, cfgBase) {
  const v = tab.getRange(1, 1, Math.min(tab.getMaxRows(), 150), 6).getValues();
  const d = tab.getRange(1, 1, Math.min(tab.getMaxRows(), 150), 6).getDisplayValues();
  let head = -1, tot = -1, adj = -1, net = -1;
  d.forEach((r, i) => {
    const b = String(r[1]).trim();
    if (head < 0 && (b.indexOf('نوع المادة') >= 0 || String(r[0]).trim() === 'ت')) head = i;
    else if (b.indexOf('المجموع الكلي للراتب') >= 0) tot = i;
    else if (tot >= 0 && adj < 0 && b.indexOf('المجموع الكلي') >= 0) adj = i;
    else if (b.indexOf('صافي الراتب') >= 0) net = i;
  });
  if (head < 0 || tot < 0 || net < 0) throw new Error('ترتيب الشريط مو مفهوم بتبويب «' + tab.getName() + '»');
  if (adj < 0 || adj >= net) adj = -1;
  const items = [];
  let free = -1;
  for (let i = head + 1; i < tot; i++) {
    const type = String(d[i][1]).trim();
    if (!type) { if (free < 0) free = i; continue; }
    const amt = Math.abs(num_(v[i][4])); if (!(amt > 0)) continue;
    items.push({ row: i + 1, type: type, count: d[i][2], date: d[i][3], amount: amt, reason: d[i][5], ded: DED_RE.test(type) });
  }
  const base = cfgBase || num_(v[tot][3]);
  const add = items.filter(x => !x.ded).reduce((a, x) => a + x.amount, 0);
  const ded = items.filter(x => x.ded).reduce((a, x) => a + x.amount, 0);
  return { base: base, items: items, add: add, ded: ded, net: base + add - ded, free: free >= 0 ? free + 1 : 0, adjRow: adj >= 0 ? adj + 1 : 0, totRow: tot + 1, netRow: net + 1, hasBase: !!cfgBase || String(d[tot][3]).trim() !== '' };
}
// ---- نسخة جاهزة من كل شريط بالذاكرة المؤقتة (صفحة الرواتب تفتح بثانية بدل ٢٠) ----
// تتحدث: فوراً بعد أي تعديل من البرنامج (finishSlip_)، وكل ٣٠ دقيقة من المؤقت (للتعديلات اليدوية بالشيت)
const SLIP_CK = (id, month) => 'qaf_slip_' + month + '_' + id;
function slipPut_(s, month, info) { try { CacheService.getScriptCache().put(SLIP_CK(s.id, month), JSON.stringify(info), 21600); } catch (e) {} }
function slipInfo_(tab, r) { return { tab: tab.getName(), gid: tab.getSheetId(), base: r.base, hasBase: r.hasBase, add: r.add, ded: r.ded, net: r.net, items: r.items }; }
function slipGet_(s, month, create) {
  const hit = CacheService.getScriptCache().get(SLIP_CK(s.id, month)); if (hit) return JSON.parse(hit);
  const tab = slipTab_(SpreadsheetApp.openById(s.id), month, create); if (!tab) return { none: true };
  const info = slipInfo_(tab, readSlip_(tab, s.base)); slipPut_(s, month, info); return info;
}
function slipWarm_(force) {
  const c = CacheService.getScriptCache(); if (!force && c.get('qaf_slip_warm')) return; c.put('qaf_slip_warm', '1', 1800);
  const m = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')).m;
  staffList_().filter(s => s.id).forEach(s => { try { const tab = slipTab_(SpreadsheetApp.openById(s.id), m, false); if (tab) slipPut_(s, m, slipInfo_(tab, readSlip_(tab, s.base))); } catch (e) {} });
}
function moneyIdFor_(year) { return year === MONEY_YEAR ? MONEY_ID : (year === MONEY_YEAR + 1 ? moneyNextId_() : ''); }
function salaryCells_(year, month) {
  const id = moneyIdFor_(year); if (!id) return null;
  const tab = SpreadsheetApp.openById(id).getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + month);
  if (!tab) return null;
  const rows = tab.getMaxRows(); const k = tab.getRange(1, 11, rows, 2).getDisplayValues();
  return { tab: tab, k: k };
}
function salaries_(p) {
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const year = Number(p.year) || fm.y, month = Number(p.month) || fm.m;
  const money = salaryCells_(year, month); const paid = paidMap_(year, month);
  return staffList_().map(s => {
    const o = { n: s.n, dept: s.dept, k: s.k, url: 'https://docs.google.com/spreadsheets/d/' + s.id + '/edit', paid: paid[s.n] || null };
    try { o.months = slipMonths_(s); } catch (e) {}
    if (money) { const from = Math.max(0, money.k.findIndex(x => /^(المدير|قسم\s)/.test(x[0].trim()))); const r = money.k.find((x, n) => n > from && x[0].trim() === s.k); o.money = r ? r[1] : null; }
    try {
      const r = slipGet_(s, month, (year === fm.y && month === fm.m) ? undefined : false); // الشهر اللي فات: مشاهدته ما تسوي تبويب
      if (r.none) { o.err = 'ماكو تبويب شهر ' + month + ' بملفها'; return o; }
      o.tab = r.tab; o.url += '#gid=' + r.gid;
      o.base = r.base; o.hasBase = r.hasBase; o.add = r.add; o.ded = r.ded; o.net = r.net; o.items = r.items;
    } catch (e) { o.err = String(e && e.message || e); }
    return o;
  });
}
function salaryAdd_(p) {
  const s = staffList_().find(x => x.n === p.emp); if (!s) throw new Error('الموظف غير معروف');
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const year = Number(p.year) || fm.y, month = Number(p.month) || fm.m;
  const amount = num_(p.amount); if (!(amount > 0)) throw new Error('اكتب المبلغ');
  const type = String(p.type || '').trim(); if (!type) throw new Error('اختار النوع');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(s.id); const tab = slipTab_(ss, month);
    if (!tab) throw new Error('ما لكيت تبويب شهر ' + month + ' بملف ' + s.n + '. سوّي التبويب الجديد وارجع جرب. ما انحفظ شي.');
    let r = readSlip_(tab, s.base);
    if (!r.hasBase) throw new Error('الراتب الأساسي مو مكتوب بشريط ' + s.n + ' (خانة المجموع الكلي للراتب). اكتبه أول. ما انحفظ شي.');
    const canon = MERGE_TYPE_(type);
    if (canon) { // تجديد/تطوير/برمجة/تاركت: سطر واحد بالشهر، الإضافة تنجمع على الموجود وتاريخه يصير اليوم
      mergeSlip_(tab, s); r = readSlip_(tab, s.base);
      const it = r.items.find(x => MERGE_TYPE_(x.type) === canon);
      if (it) {
        const why = [String(it.reason || '').trim(), String(p.reason || '').trim()].filter(String).filter((x, i, a) => a.indexOf(x) === i).join('، ');
        tab.getRange(it.row, 2, 1, 5).setValues([[canon, cnt_(it.count) + (num_(p.count) || 1), fmt_(new Date(), 'M/d'), it.amount + amount, why]]);
        return finishSlip_(s, tab, year, month);
      }
    }
    if (!r.free) r = slipGrow_(tab, s);
    if (!r.free) throw new Error('شريط ' + s.n + ' مليان، ماكو سطر فارغ. ما انحفظ شي.');
    tab.getRange(r.free, 2, 1, 5).setValues([[canon || type, p.count || 1, canon ? fmt_(new Date(), 'M/d') : String(p.date || ''), amount, String(p.reason || '')]]);
    return finishSlip_(s, tab, year, month);
  } finally { lock.releaseLock(); }
}
// الأنواع اللي تنجمع بسطر واحد («عمولة» القديمة = تاركت)
const MERGE_TYPE_ = (t) => { t = String(t || '').trim(); if (/^عمول/.test(t) || /^تارك/.test(t)) return 'تاركت'; return ['تجديد', 'تطوير', 'برمجة'].indexOf(t) >= 0 ? t : ''; };
const cnt_ = (c) => num_(c) || 1;
// يجمع الأسطر المكررة لنفس النوع بسطر واحد (العدد والمبلغ ينجمعون، التاريخ آخر واحد)
function mergeSlip_(tab, s) {
  const r = readSlip_(tab, s.base); const g = {};
  r.items.forEach(it => { const c = MERGE_TYPE_(it.type); if (c) (g[c] = g[c] || []).push(it); });
  let ch = false;
  Object.keys(g).forEach(c => {
    const a = g[c]; if (a.length < 2 && a[0].type === c) return;
    const why = a.map(x => String(x.reason || '').trim()).filter(String).filter((x, i, b) => b.indexOf(x) === i).join('، ');
    const date = a.map(x => String(x.date || '').trim()).filter(String).pop() || '';
    tab.getRange(a[0].row, 2, 1, 5).setValues([[c, a.reduce((t, x) => t + cnt_(x.count), 0), date, a.reduce((t, x) => t + x.amount, 0), why]]);
    a.slice(1).forEach(x => tab.getRange(x.row, 2, 1, 5).clearContent()); ch = true;
  });
  if (ch) SpreadsheetApp.flush();
  return ch;
}
// مرة وحدة: جمع المكرر بشرائط الشهر الحالي لكل الموظفين
function slipMergeOnce_() {
  const pr = PropertiesService.getScriptProperties(); if (pr.getProperty('slip_merge_v1')) return 'done';
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const out = [];
  const lock = LockService.getScriptLock(); if (!lock.tryLock(20000)) return 'busy';
  try {
    staffList_().filter(x => x.id).forEach(s => { try { const tab = slipTab_(SpreadsheetApp.openById(s.id), fm.m, false); if (tab && mergeSlip_(tab, s)) { finishSlip_(s, tab, fm.y, fm.m); out.push(s.n); } } catch (e) { out.push(s.n + ': ' + (e.message || e)); } });
  } finally { lock.releaseLock(); }
  pr.setProperty('slip_merge_v1', fmt_(new Date(), 'yyyy-MM-dd HH:mm') + ' ' + out.join(' | '));
  return out;
}
function finishSlip_(s, tab, year, month) {
  SpreadsheetApp.flush();
  const r = readSlip_(tab, s.base);
  const parts = [String(r.base)]; if (r.add) parts.push('+' + r.add); if (r.ded) parts.push('-' + r.ded);
  if (s.base) tab.getRange(r.totRow, 4).setValue(s.base);
  if (r.adjRow) tab.getRange(r.adjRow, 4).setValue(parts.length > 1 ? parts.join('') + '=' + r.net : '');
  tab.getRange(r.netRow, 4).setValue(r.net);
  slipPut_(s, month, slipInfo_(tab, r)); // النسخة الجاهزة تتحدث فوراً
  let money = 'ماكو ملف خاص جدا لهالسنة';
  let m = salaryCells_(year, month);
  if (m && !m.k.some(x => /^(المدير|قسم\s)/.test(String(x[0]).trim()))) { try { salaryPrep_(year, month); m = salaryCells_(year, month); } catch (e) {} } // شهر جديد: نجهز قسم الرواتب وحده
  if (m) {
    // الرواتب تبدي من سطر «المدير» (أو أول «قسم»)؛ الصرفيات اللي فوكها ما تنلمس حتى لو الاسم يشبه
    const from = Math.max(0, m.k.findIndex(x => /^(المدير|قسم\s)/.test(x[0].trim())));
    let i = m.k.findIndex((x, n) => n > from && x[0].trim() === s.k);
    if (i < 0 && from > 0) { try { i = salaryAddName_(m, from, s); } catch (e) { i = -1; } } // موظف مو موجود: نضيفه بقسمه
    if (i >= 0) { m.tab.getRange(i + 1, 12).setValue(r.net); money = 'انكتب ' + r.net + ' يم «' + s.k + '» بشهر ' + month; }
    else money = 'ما لكيت «' + s.k + '» بقسم الرواتب بخاص جدا';
  }
  return { net: r.net, base: r.base, add: r.add, ded: r.ded, money: money };
}
function salaryDel_(p) {
  const s = staffList_().find(x => x.n === p.emp); if (!s) throw new Error('الموظف غير معروف');
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const year = Number(p.year) || fm.y, month = Number(p.month) || fm.m;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const tab = slipTab_(SpreadsheetApp.openById(s.id), month);
    if (!tab) throw new Error('ما لكيت تبويب شهر ' + month + ' بملف ' + s.n);
    const r = readSlip_(tab, s.base);
    const it = r.items.find(x => x.row === Number(p.row));
    if (!it || it.type !== String(p.type || '').trim() || it.amount !== num_(p.amount)) throw new Error('الشريط تغيّر من فتحته. حدّث الصفحة وجرب مرة ثانية. ما انحذف شي.');
    tab.getRange(it.row, 2, 1, 5).clearContent();
    try { attExcuse_(s, it, year, month); } catch (e) {}
    return finishSlip_(s, tab, year, month);
  } finally { lock.releaseLock(); }
}


// ---- أشهر الموظف (من شهر 12/2026 لحد الشهر الحالي، بس الأشهر اللي إله بيها شريط) ----
const SLIP_START = { y: 2026, m: 12 };
function slipSeq_() {
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const out = []; let y = SLIP_START.y, m = SLIP_START.m;
  while (y < fm.y || (y === fm.y && m <= fm.m)) { out.push({ y: y, m: m }); m++; if (m > 12) { m = 1; y++; } if (out.length > 36) break; }
  return out;
}
function slipMonths_(s) {
  const seq = slipSeq_(), cur = seq[seq.length - 1], ck = 'qaf_slipm_' + s.id + '_' + cur.y + cur.m;
  const C = CacheService.getScriptCache(), hit = C.get(ck); if (hit) return JSON.parse(hit);
  let have = {}; try { SpreadsheetApp.openById(s.id).getSheets().forEach(t => { have[tabMonth_(t.getName())] = 1; }); } catch (e) {}
  const out = seq.filter((x, i) => i === seq.length - 1 || have[x.m]); // الشهر الحالي دائماً (ينسوى أول ما ينفتح)
  C.put(ck, JSON.stringify(out), 21600); return out;
}
// شريط شهر معيّن (الحالي: نفس القديم، اللي فات: مشاهدة بس وما ينسوى تبويب)
function slipView_(s, year, month) {
  const seq = slipSeq_(), cur = seq[seq.length - 1];
  year = Number(year) || cur.y; month = Number(month) || cur.m;
  if (!seq.some(x => x.y === year && x.m === month)) throw new Error('هذا الشهر مو متاح');
  if (year === cur.y && month === cur.m) return Object.assign({ y: year, m: month, past: false }, slipGet_(s, month));
  const tab = slipTab_(SpreadsheetApp.openById(s.id), month, false); if (!tab) return { y: year, m: month, past: true, none: true };
  return Object.assign({ y: year, m: month, past: true }, slipInfo_(tab, readSlip_(tab, 0)));
}
function slipMonth_(p) {
  const s = staffList_().find(x => x.n === p.emp); if (!s) throw new Error('الموظف غير معروف');
  const r = slipView_(s, p.year, p.month);
  return Object.assign({ n: s.n, months: slipMonths_(s), url: 'https://docs.google.com/spreadsheets/d/' + s.id + '/edit' + (r.gid != null ? '#gid=' + r.gid : '') }, r);
}

// ---- تسليم الرواتب (تبويب مخفي): ما يغير أي رقم، بس يسجل التسليم ويبعث إشعار للموظف ----
const paidSheet_ = () => hidden_('تسليم الرواتب', ['الشهر', 'الموظف', 'المبلغ', 'التاريخ', 'بواسطة']);
const ymKey_ = (y, m) => y + '-' + ('0' + m).slice(-2);
function paidMap_(y, m) {
  const sh = paidSheet_(), n = sh.getLastRow() - 1, out = {}; if (n < 1) return out; const k = ymKey_(y, m);
  sh.getRange(2, 1, n, 5).getDisplayValues().forEach(r => { if (r[0] === k) out[r[1]] = { amt: num_(r[2]), at: r[3], by: r[4] }; });
  return out;
}
function salaryPaid_(p, who) {
  const s = staffList_().find(x => x.n === p.emp); if (!s) throw new Error('الموظف غير معروف');
  const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const y = Number(p.year) || fm.y, m = Number(p.month) || fm.m, k = ymKey_(y, m);
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = paidSheet_(), n = sh.getLastRow() - 1; const v = n > 0 ? sh.getRange(2, 1, n, 2).getDisplayValues() : [];
    const i = v.findIndex(r => r[0] === k && r[1] === s.n);
    if (p.undo) { if (i >= 0) sh.deleteRow(i + 2); return { paid: null }; }
    const amt = Number(p.amount) || 0, at = fmt_(new Date(), 'yyyy-MM-dd HH:mm'), by = (who && who.name) || 'الإدارة';
    if (i >= 0) sh.getRange(i + 2, 3, 1, 3).setValues([[amt, at, by]]); else sh.appendRow(["'" + k, s.n, amt, at, by]);
    try { notify_('name:' + s.n, '✅ تم استلام راتب شهر ' + m + ' – المبلغ ' + amt.toLocaleString('en-US') + ' ألف', '#myslip', 'paid-' + k + '-' + s.n + '-' + at); } catch (e) {}
    return { paid: { amt: amt, at: at, by: by } };
  } finally { lock.releaseLock(); }
}

// ---- تجهيز قسم الرواتب بتبويب الشهر بخاص جدا (حتى محد يحتاج يفتح الشيت) ----
function moneyTabOf_(y, m) { const id = moneyIdFor_(y); if (!id) return null; return SpreadsheetApp.openById(id).getSheets().find(t => t.getName().replace(/\s/g, '') === 'شهر' + m) || null; }
function salaryBlock_(tab) {
  const k = tab.getRange(1, 11, tab.getMaxRows(), 1).getDisplayValues().map(r => String(r[0]).trim());
  const a = k.findIndex(x => /^(المدير|قسم\s)/.test(x)); if (a < 0) return null;
  let z = k.findIndex((x, i) => i > a && /المجموع/.test(x)); if (z < 0) z = k.length;
  let e = a; for (let i = a; i < z; i++) if (k[i]) e = i;
  return { a: a, e: e, z: z };
}
function salaryPrep_(y, m) {
  const tab = moneyTabOf_(y, m); if (!tab) throw new Error('ما لكيت تبويب شهر ' + m);
  if (salaryBlock_(tab)) return 'موجود';
  let py = y, pm = m - 1; if (pm < 1) { pm = 12; py--; }
  const src = moneyTabOf_(py, pm); const b = src && salaryBlock_(src); if (!b) throw new Error('ماكو قسم رواتب بالشهر اللي قبله');
  const n = b.e - b.a + 1, r0 = b.a + 1;
  const tk = tab.getRange(r0, 11, n, 2).getDisplayValues(); if (tk.some(r => String(r[0]).trim() || String(r[1]).trim())) throw new Error('الخانات بقسم الرواتب مو فارغة، ما نسخت شي');
  const sr = src.getRange(r0, 11, n, 2), tr = tab.getRange(r0, 11, n, 2);
  tr.setValues(sr.getDisplayValues().map(r => [r[0], ''])); // الأسماء بس، الرواتب تنكتب من الشرائط
  try { tr.setBackgrounds(sr.getBackgrounds()); tr.setFontWeights(sr.getFontWeights()); tr.setFontColors(sr.getFontColors()); tr.setHorizontalAlignments(sr.getHorizontalAlignments()); } catch (e) {}
  return 'انسخ ' + n + ' سطر من شهر ' + pm;
}
function salaryAddName_(m, from, s) {
  const k = m.k.map(r => String(r[0]).trim()); let z = k.findIndex((x, i) => i > from && /المجموع/.test(x)); if (z < 0) z = k.length;
  const dep = String(s.dept || '').replace(/^ال/, ''); let h = k.findIndex((x, i) => i >= from && i < z && /^قسم\s/.test(x) && dep && x.indexOf(dep) >= 0);
  let i = -1;
  if (h >= 0) { for (let j = h + 1; j < z && !/^(قسم\s|المدير)/.test(k[j]); j++) if (!k[j] && !String(m.k[j][1]).trim()) { i = j; break; } }
  if (i < 0) { let last = from; for (let j = from; j < z; j++) if (k[j]) last = j; if (last + 1 < z && !String(m.k[last + 1][1]).trim()) i = last + 1; }
  if (i < 0) return -1;
  m.tab.getRange(i + 1, 11).setValue(s.k); m.k[i][0] = s.k; return i;
}
function salaryPrepDaily_() {
  const pr = PropertiesService.getScriptProperties(), day = fmt_(new Date(), 'yyyy-MM-dd'); if (pr.getProperty('sal_prep') === day) return;
  pr.setProperty('sal_prep', day); const fm = slipMonthOf_(day); try { salaryPrep_(fm.y, fm.m); } catch (e) {}
}

// ================= سجل الوصولات + جرد الوصولات (للإدارة) =================
const LOG_TAB = 'سجل الوصولات';
// كل سنة مالية إلها سجلها بملف خاص جدا مالتها (من 12/28 الوصل يحسب على السنة الجاية)
function logYearOf_(iso) { const a = String(iso || '').split('-').map(Number); if (a.length !== 3 || !a[0]) return MONEY_YEAR; return (a[1] === 12 && a[2] >= 28) ? a[0] + 1 : a[0]; }
function logSheetsAll_() { // كل السجلات الموجودة (السنة الحالية والجاية)
  return [MONEY_YEAR, MONEY_YEAR + 1].map(y => { const id = moneyIdFor_(y); if (!id) return null; try { return SpreadsheetApp.openById(id).getSheetByName(LOG_TAB); } catch (e) { return null; } }).filter(Boolean);
}
function logSheet_(y) {
  const id = moneyIdFor_(y || MONEY_YEAR) || MONEY_ID; const ss = SpreadsheetApp.openById(id);
  let sh = ss.getSheetByName(LOG_TAB);
  if (!sh) {
    sh = ss.insertSheet(LOG_TAB); sh.hideSheet();
    sh.getRange(1, 1, 1, 16).setValues([['وقت الحفظ', 'رقم الوصل', 'تاريخ الوصل', 'التحويل', 'العميل', 'الشركة', 'الرقم', 'الخدمات', 'تفاصيل', 'المجموع', 'الخصم', 'الواصل', 'المتبقي', 'الموظفة', 'النوع', 'ملاحظة']]);
    sh.setFrozenRows(1);
    try { // نفس ترتيب سجل 2026: عنوان غامق، يمين لليسار، مبالغ بفواصل، أعمدة البرنامج مخفية
      sh.setRightToLeft(true); sh.getRange(1, 1, 1, 17).setBackground('#2D3740').setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
      sh.getRange(2, 1, sh.getMaxRows() - 1, 17).setHorizontalAlignment('center'); sh.getRange(2, 10, sh.getMaxRows() - 1, 4).setNumberFormat('#,##0');
      sh.getRange(2, 12, sh.getMaxRows() - 1, 1).setFontColor('#17663F').setFontWeight('bold'); sh.getRange(2, 13, sh.getMaxRows() - 1, 1).setFontColor('#A32D2D').setFontWeight('bold');
      [150, 90, 90, 90, 150, 150, 110, 300, 100, 100, 100, 100, 100, 100, 100, 180].forEach((w, i) => sh.setColumnWidth(i + 1, w)); sh.hideColumns(9); sh.hideColumns(17);
      sh.getRange(1, 1, Math.max(1000, sh.getMaxRows()), 16).applyRowBanding(SpreadsheetApp.BandingTheme.LIGHT_GREY, true, false);
    } catch (e) {}
    try { const pr = sh.protect().setDescription('سجل الوصولات – للإدارة بس'); pr.removeEditors(pr.getEditors()); } catch (e) {}
  }
  return sh;
}
function logReceipt_(d, no, kind, U) {
  try {
    logSheet_(logYearOf_(d.iso)).appendRow([new Date(), no, String(d.iso || ''), (BLOCKS[d.transfer] || {}).short || '', d.client || '', d.company || '', d.phone || '',
      d.work || '', JSON.stringify(d.items || []), Number(d.total) || 0, Number(d.disc) || 0, Number(d.paid) || 0, Number(d.rest) || 0, d.staff || '', kind, d.note || '', JSON.stringify(U || {})]);
  } catch (e) { /* السجل ما يوكف الحفظ */ }
}
function receiptsDay_(p) {
  const parts = String(p.iso || '').split('-').map(Number); if (parts.length !== 3) throw new Error('التاريخ غلط');
  let pm = parts[1], py = parts[0]; if (parts[2] >= 28) { pm++; if (pm > 12) { pm = 1; py++; } }
  const id = py === MONEY_YEAR ? MONEY_ID : (py === MONEY_YEAR + 1 ? moneyNextId_() : '');
  if (!id) throw new Error('ملف خاص جدا لسنة ' + py + ' مو مضبوط');
  const ss = SpreadsheetApp.openById(id);
  const tab = ss.getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + pm);
  if (!tab) throw new Error('ما لكيت تبويب شهر ' + pm);
  const want = parts[1] + '/' + parts[2];
  const rows = tab.getMaxRows(); const out = [];
  Object.keys(BLOCKS).forEach(k => {
    const b = BLOCKS[k]; const v = tab.getRange(1, b.col, rows, 3).getDisplayValues(); const raw = tab.getRange(1, b.col + 1, rows, 2).getValues();
    for (let i = 2; i < v.length; i++) {
      if (String(v[i][0]).indexOf('المجموع') >= 0) break;
      // التاريخ بأي صيغة: تاريخ حقيقي، أو 12/19، أو 2026/12/19
      let md = ''; const rd = raw[i][0];
      if (rd instanceof Date) md = (rd.getMonth() + 1) + '/' + rd.getDate();
      else { const m = String(v[i][1]).trim().replace(/\\/g, '/').match(/(\d+)\s*\/\s*(\d+)\s*$/); if (m) md = Number(m[1]) + '/' + Number(m[2]); }
      if (md !== want) continue;
      out.push({ br: b.short, name: String(v[i][0]).trim(), paidK: Number(raw[i][1]) || num_(v[i][2]), row: i + 1 });
    }
  });
  // تفاصيل الفاتورة من سجل الوصولات
  let log = [];
  try { log = []; logSheetsAll_().forEach(sh => { if (sh.getLastRow() > 1) log = log.concat(sh.getRange(2, 1, sh.getLastRow() - 1, 16).getValues()); }); if (log.length) log = log.filter(r => String(r[2]) === String(p.iso)); } catch (e) {}
  const used = new Set();
  out.forEach(o => {
    const j = log.findIndex((r, ix) => !used.has(ix) && r[3] === o.br && (String(r[4]).trim() === o.name || String(r[5]).trim() === o.name));
    if (j >= 0) { used.add(j); const r = log[j]; let items = []; try { items = JSON.parse(r[8] || '[]'); } catch (e) {}
      o.inv = { no: r[1], client: r[4], company: r[5], phone: r[6], work: r[7], items: items, total: r[9], disc: r[10], paid: r[11], rest: r[12], staff: r[13], kind: r[14] }; }
  });
  // وصولات فحص مجانية (ما إلها سطر بخاص جدا)
  log.forEach((r, ix) => { if (!used.has(ix) && r[14] === 'فحص') out.push({ br: r[3], name: r[4] || r[5], paidK: 0, free: true, inv: { no: r[1], client: r[4], company: r[5], phone: r[6], work: r[7], items: [], total: 0, disc: 0, paid: 0, rest: 0, staff: r[13], kind: r[14] } }); });
  return out;
}


// ---- وصولات العملاء (للمدير): من «سجل الوصولات»، حسب الشهر المالي (28→27) + بحث، 50 بالمرة ----
function recMonth_(p) {
  const day = /^\d{4}-\d{2}-\d{2}$/.test(String(p.day || '')) ? String(p.day) : ''; // يوم واحد (افتراضي الصفحة: اليوم)
  const y = Number(p.y), m = Number(p.m); if (!day && (!y || !m)) throw new Error('اختار السنة والشهر');
  const lim = Math.min(500, Math.max(1, Number(p.lim) || 50));
  const q = String(p.q || '').trim(), qp = normPh_(q), off = Math.max(0, Number(p.off) || 0);
  let v = []; logSheetsAll_().forEach(sh => { const n = sh.getLastRow() - 1; if (n > 0) v = v.concat(sh.getRange(2, 1, n, 16).getValues()); });
  v.sort((a, b) => (a[0] instanceof Date ? a[0].getTime() : 0) - (b[0] instanceof Date ? b[0].getTime() : 0)); const out = [];
  for (let i = v.length - 1; i >= 0; i--) {
    const r = v[i]; let iso = String(r[2] || '').trim(); if (!/^\d{4}-\d{2}-\d{2}$/.test(iso) && r[0] instanceof Date) iso = fmt_(r[0], 'yyyy-MM-dd');
    const a = iso.split('-').map(Number); if (a.length !== 3) continue; let fy = a[0], fm = a[1]; if (a[2] >= 28) { fm++; if (fm > 12) { fm = 1; fy++; } }
    if (day ? iso !== day : (fy !== y || fm !== m)) continue;
    if (p.br && String(r[3]).trim() !== p.br) continue;
    if (q && !([r[1], r[4], r[5], r[6], r[13]].join(' ').indexOf(q) >= 0 || (qp.length >= 4 && normPh_(r[6]).indexOf(qp) >= 0))) continue;
    let items = []; try { items = JSON.parse(r[8] || '[]'); } catch (e) {}
    out.push({ no: String(r[1]), date: a[1] + '/' + a[2] + '/' + a[0], time: r[0] instanceof Date ? fmt_(r[0], 'HH:mm') : '', br: String(r[3]), cl: String(r[4]), co: String(r[5]), ph: String(r[6]), work: String(r[7]), items: items,
      total: Number(r[9]) || 0, disc: Number(r[10]) || 0, paid: Number(r[11]) || 0, rest: Number(r[12]) || 0, staff: String(r[13]), kind: String(r[14]), note: String(r[15]) });
  }
  return { list: out.slice(off, off + lim), total: out.length, more: out.length > off + lim };
}

// ================= المستخدمين: رمز لكل موظف =================
// الأدوار: manager = المديرة (كل أعمدة المتابعة)، office = إداري (كل أعمدة التواريخ)، staff = موظف (خانة اليوم بس)
const USERS_TAB = 'المستخدمين';
function usersSheet_() {
  const ss = SpreadsheetApp.openById(MONEY_ID);
  let sh = ss.getSheetByName(USERS_TAB);
  if (!sh) {
    sh = ss.insertSheet(USERS_TAB); sh.hideSheet();
    sh.getRange(1, 1, 1, 5).setValues([['الاسم', 'الرمز', 'الدور', 'فعال', 'القسم']]); sh.setFrozenRows(1);
    try { const pr = sh.protect().setDescription('رموز الموظفين – للإدارة بس'); pr.removeEditors(pr.getEditors()); } catch (e) {}
  }
  if (sh.getMaxColumns() < 5) { sh.insertColumnsAfter(sh.getMaxColumns(), 5 - sh.getMaxColumns()); sh.getRange(1, 5).setValue('القسم'); }
  return sh;
}
function userRows_() {
  const c = CacheService.getScriptCache(); const hit = c.get('qaf_users');
  if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(MONEY_ID).getSheetByName(USERS_TAB);
  const nc = sh ? Math.min(5, sh.getMaxColumns()) : 4;
  const rows = (sh && sh.getLastRow() > 1) ? sh.getRange(2, 1, sh.getLastRow() - 1, nc).getDisplayValues()
    .map(r => ({ name: r[0].trim(), pin: r[1].trim(), role: r[2].trim() || 'staff', active: r[3].trim() !== 'لا', dept: String(r[4] || '').trim() })).filter(r => r.name) : [];
  c.put('qaf_users', JSON.stringify(rows), 120);
  return rows;
}
function users_() {
  CacheService.getScriptCache().remove('qaf_users');
  // الرموز المشتركة القديمة تنحفظ بالجدول مرة وحدة حتى تنعرض وتتغير من نفس المكان
  const rows0 = userRows_(); const sh = usersSheet_(); let added = false;
  [['المدير', ADMIN_PIN, 'admin'], ['الإداريين', STAFF_PIN, 'office']].forEach(([n, pin, role]) => { if (pin && !rows0.some(r => r.name === n)) { sh.appendRow([n, "'" + pin, role, 'نعم']); added = true; } });
  if (added) CacheService.getScriptCache().remove('qaf_users');
  return userRows_().map(u => ({ name: u.name, role: u.role, dept: u.dept, active: u.active, hasPin: !!u.pin, pinEnd: u.pin ? u.pin.slice(-2) : '', group: !!GROUPS_[u.name] }));
}
function userSave_(p) {
  const name = String(p.name || '').trim(); if (!name) throw new Error('اكتب الاسم');
  if (GROUPS_[name] && p.remove) { p.remove = false; p.active = false; } // الرمز المشترك ما ينحذف حتى ما يرجع القديم، ينوقف بس
  const DEPT_ROLE = { 'مدير': 'admin', 'الإداريين': 'office', 'الترويج': 'staff', 'البرمجة والحسابات': 'staff', 'الاستوديو': 'slip', 'الكول سنتر': 'slip' };
  const dept = String(p.dept || '').trim();
  const role = GROUPS_[name] || DEPT_ROLE[dept] || (['admin', 'manager', 'office', 'staff', 'slip'].indexOf(p.role) >= 0 ? p.role : 'staff'); // المالك بس يوصل هنا (need_ admin)
  const pin = String(p.pin || '').trim();
  if (pin && !/^\d{4,8}$/.test(pin)) throw new Error('الرمز لازم يكون أرقام، من 4 لـ 8');
  if (pin && !GROUPS_[name] && (pin === ADMIN_PIN || pin === STAFF_PIN)) throw new Error('هذا الرمز مستخدم، اختار غيره');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = usersSheet_(); CacheService.getScriptCache().remove('qaf_users');
    const all = userRows_();
    if (pin && all.some(u => u.pin === pin && u.name !== name)) throw new Error('هذا الرمز مستخدم لموظف ثاني، اختار غيره');
    // ما نخلي النظام بدون مدير: لازم يبقى رمز مدير واحد شغال على الأقل
    const after = p.remove ? all.filter(u => u.name !== name) : all.map(u => u.name === name ? { role: role, active: p.active !== false, pin: pin || u.pin } : u);
    if (!after.some(u => (u.role === 'admin' || u.role === 'manager') && u.active && u.pin) && all.some(u => (u.role === 'admin' || u.role === 'manager') && u.active && u.pin)) throw new Error('لازم يبقى رمز مدير واحد شغال على الأقل، حتى ما تنقفل برا النظام');
    const vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues() : [];
    const i = vals.findIndex(r => r[0].trim() === name);
    if (p.remove) { if (i >= 0) sh.deleteRow(i + 2); }
    else if (i >= 0) { const r = i + 2; if (pin) sh.getRange(r, 2).setValue("'" + pin); sh.getRange(r, 3).setValue(role); sh.getRange(r, 4).setValue(p.active === false ? 'لا' : 'نعم'); if (dept) sh.getRange(r, 5).setValue(dept); }
    else { if (!pin) throw new Error('اكتب رمز للموظف الجديد'); sh.appendRow([name, "'" + pin, role, p.active === false ? 'لا' : 'نعم', dept]); }
    CacheService.getScriptCache().remove('qaf_users');
    return users_();
  } finally { lock.releaseLock(); }
}

// تعديل أعمدة سطر العميل (المديرة والمالك بس)
function saveRow_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row); if (!(row >= lay_(sh).first)) throw new Error('بيانات ناقصة');
    const cur = sh.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(p.co0 || '') || cur[3].trim() !== String(p.ph0 || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    const f = p.f || {};
    const L = lay_(sh); const map = { co: 1, br: 2, cl: 3, ph: 4, work: 5, date: 6, staff: 7, idc: L.idc, exp: L.cols };
    Object.keys(f).forEach(k => { if (map[k]) sh.getRange(row, map[k]).setValue(String(f[k] == null ? '' : f[k])); });
    return { ok: true };
  } finally { lock.releaseLock(); }
}


// ================= إلغاء وصل (للمالك والمديرة) =================
function findFollowRow_(fs, co, ph, hint) {
  const v = fs.getRange(1, 1, fs.getLastRow(), 4).getDisplayValues();
  const ok = (k) => v[k] && v[k][0].trim() === String(co).trim() && v[k][3].trim() === String(ph).trim();
  if (hint && ok(hint - 1)) return hint;
  for (let d = 1; d < 60; d++) { if (ok(hint - 1 + d)) return hint + d; if (ok(hint - 1 - d)) return hint - d; }
  const k = v.findIndex((r, i) => ok(i)); return k >= 0 ? k + 1 : 0;
}
function cancelReceipt_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const out = []; const iso = String(p.iso || ''); const no = String(p.no || '');
    let lg = logSheet_(logYearOf_(iso)); // سجل سنة الوصل، وإذا ما لكاه نشوف السجلات الثانية
    let li = -1, r = null, U = null;
    if (no) for (const sh of [lg].concat(logSheetsAll_().filter(x => x.getParent().getId() !== lg.getParent().getId()))) {
      if (!sh || sh.getLastRow() < 2) continue;
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues();
      li = rows.findIndex(x => String(x[1]) === no && String(x[2]) === iso && String(x[14]).indexOf('ملغي') < 0);
      if (li >= 0) { lg = sh; r = rows[li]; try { U = JSON.parse(r[16] || '{}'); } catch (e) { U = {}; } break; }
    }
    // 1) خاص جدا
    const m = U && U.money ? U.money : (p.br && p.row ? (() => { const k = Object.keys(BLOCKS).find(x => BLOCKS[x].short === p.br); const parts = iso.split('-').map(Number); let pm = parts[1], py = parts[0]; if (parts[2] >= 28) { pm++; if (pm > 12) { pm = 1; py++; } }
        const id = py === MONEY_YEAR ? MONEY_ID : (py === MONEY_YEAR + 1 ? moneyNextId_() : ''); const t = id && SpreadsheetApp.openById(id).getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + pm);
        return k && t ? { id: id, tab: t.getName(), row: Number(p.row), col: BLOCKS[k].col, name: String(p.name || '') } : null; })() : null);
    if (m) {
      const t = SpreadsheetApp.openById(m.id).getSheetByName(m.tab); const c = t.getRange(m.row, m.col, 1, 3);
      if (String(c.getDisplayValues()[0][0]).trim() === String(m.name).trim()) { c.clearContent(); out.push('خاص جدا ← انمسح سطر ' + m.row); }
      else out.push('خاص جدا ← السطر تغيّر، ما انلمس');
    }
    // 2) المديونية
    const ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB);
    if (U && U.debt) {
      const cur = ds.getRange(U.debt.row, 1, 1, 5).getDisplayValues()[0];
      if (cur[0].trim() === U.debt.co.trim() && cur[2].trim() === U.debt.cl.trim()) { ds.getRange(U.debt.row, 1, 1, 5).clearContent().setBackground(null); out.push('المديونية ← انمسح سطر ' + U.debt.row); }
      else out.push('المديونية ← السطر تغيّر، ما انلمس');
    } else if (no && !U) {
      const v = ds.getRange(1, 1, ds.getLastRow(), 5).getDisplayValues();
      v.forEach((x, k) => { if (String(x[4]).indexOf('وصل ' + no + ' ·') === 0) { ds.getRange(k + 1, 1, 1, 5).clearContent().setBackground(null); out.push('المديونية ← انمسح سطر ' + (k + 1)); } });
    }
    if (U && U.pay) U.pay.filter(x => x.del && x.vals).sort((a, b) => a.row - b.row).forEach(x => { // سطر انحذف لأن انسدد: يرجع بمكانه
      if (x.row > ds.getMaxRows()) ds.insertRowAfter(ds.getMaxRows()); else ds.insertRowBefore(x.row); ds.getRange(x.row, 1, 1, x.vals.length).setValues([x.vals]); if (x.bgs) ds.getRange(x.row, 1, 1, x.bgs.length).setBackgrounds([x.bgs]);
      ds.getRange(x.row, 4).setValue(x.prev); out.push('المديونية ← رجع سطر ' + x.row + ' (' + x.co + ')'); });
    if (U && U.pay) U.pay.filter(x => !x.del).forEach(x => { const cur = ds.getRange(x.row, 1, 1, 4).getDisplayValues()[0];
      if (cur[0].trim() === x.co && cur[2].trim() === x.cl) { ds.getRange(x.row, 4).setValue(x.prev); ds.getRange(x.row, 1, 1, 5).setBackground(x.prevBg); out.push('المديونية ← رجع مبلغ سطر ' + x.row + ' إلى ' + x.prev); } });
    // 3) المتابعة
    if (U && (U.followUpd || U.payFollow || (U.followNew && U.followNew.length))) {
      const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
      if (U.followNew && U.followNew.length) {
        const v = fs.getRange(1, 1, fs.getLastRow(), 5).getDisplayValues(); const del = [];
        U.followNew.forEach(n => { const k = v.findIndex((x, i) => del.indexOf(i) < 0 && x[0].trim() === String(n[0]).trim() && x[2].trim() === String(n[2]).trim() && x[3].trim() === String(n[3]).trim() && x[4].trim() === String(n[4]).trim()); if (k >= 0) del.push(k); });
        del.sort((a, b) => b - a).forEach(k => { fs.deleteRow(k + 1); out.push('المتابعة ← انمسح سطر ' + (k + 1)); });
      }
      if (U.followUpd) { const f = U.followUpd; const row = findFollowRow_(fs, f.co, f.ph, f.row);
        if (row) { fs.getRange(row, 2, 1, 6).setValues([f.prev]); fs.getRange(row, f.dayCol).setValue(f.prevDay); fs.getRange(row, 1, 1, cols_(fs)).setBackground(f.prevBg);
          (f.cells || []).forEach(c => fs.getRange(row, c[0]).setValue(c[1])); if (f.exp != null && f.expCleared) fs.getRange(row, cols_(fs)).setValue("'" + f.exp); try { paintRowEnds_(fs, row); } catch (e) {} if (f.moved && f.moved < row) try { fs.moveRows(fs.getRange(row, 1, 1, fs.getMaxColumns()), f.moved); } catch (e) {} out.push('المتابعة ← رجع سطر العميل ' + row + ' مثل ما كان'); }
        else out.push('المتابعة ← ما لكيت سطر العميل، صلحه بيدك'); }
      if (U.payFollow) { const f = U.payFollow; const row = findFollowRow_(fs, f.co, f.ph, f.row); if (row) { fs.getRange(row, 1, 1, cols_(fs)).setBackground(f.prevBg); out.push('المتابعة ← رجع لون سطر العميل'); }
        (f.more || []).forEach(r0 => { const r = findFollowRow_(fs, f.co, f.ph, r0); if (r && r === r0) fs.getRange(r, 1, 1, cols_(fs)).setBackground(COLOR_OWE); }); }
    } else if (!U) out.push('المتابعة ← هذا وصل قديم قبل سجل التراجع، صلح سطر المتابعة بيدك إذا انضاف');
    // 4) السجل
    if (li >= 0) { lg.getRange(li + 2, 15).setValue('ملغي (' + r[14] + ')'); lg.getRange(li + 2, 16).setValue(String(r[15] || '') + ' | ألغاه ' + ((USER_ && USER_.name) || 'الإدارة') + ' ' + Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy-MM-dd HH:mm')); }
    else if (lg) lg.appendRow([new Date(), no || '—', iso, p.br || '', p.name || '', '', '', '', '', 0, 0, 0, 0, '', 'ملغي', 'إلغاء وصل قديم بدون تفاصيل', '']);
    return { done: out };
  } finally { lock.releaseLock(); }
}


// ================= روابط الملفات الشهرية (متابعة كل شهر + خاص جدا للسنة الجاية) =================
const CFG_TAB = 'الإعدادات';
function cfg_() {
  const c = CacheService.getScriptCache(); const hit = c.get('qaf_cfg'); if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(MONEY_ID).getSheetByName(CFG_TAB); const o = {};
  if (sh && sh.getLastRow() > 0) sh.getRange(1, 1, sh.getLastRow(), 2).getDisplayValues().forEach(r => { if (r[0]) o[r[0].trim()] = r[1].trim(); });
  c.put('qaf_cfg', JSON.stringify(o), 120); return o;
}
function ym_(d) { const t = Utilities.formatDate(d || new Date(), 'Asia/Baghdad', 'yyyy-MM'); return t; }
// ملف المتابعة: ملف الشهر الحالي إذا انربط، وإلا آخر شهر مربوط قبله، وإلا ملف 12- 2026
function followPick_() {
  const cfg = cfg_(); const now = ym_();
  // بعد «نفذ النقل» (من يوم 28): البرنامج يعتمد ملف الشهر الجاي فوراً، والشهر السابق يبقى أرشيف
  const td = new Date(), dd = Number(Utilities.formatDate(td, 'Asia/Baghdad', 'd'));
  if (dd >= 28) { const nk = Utilities.formatDate(new Date(td.getFullYear(), td.getMonth() + 1, 15), 'Asia/Baghdad', 'yyyy-MM');
    if (cfg['roll:' + nk] && cfg['follow:' + nk]) return { id: cfg['follow:' + nk], key: nk }; }
  const keys = Object.keys(cfg).filter(k => /^follow:\d{4}-\d{2}$/.test(k) && k.slice(7) <= now).sort();
  if (keys.length) { const k = keys[keys.length - 1]; return { id: cfg[k], key: k.slice(7) }; }
  return { id: FOLLOW_ID, key: '2026-12' };
}
function followId_() { return followPick_().id; }
function followInfo_() { const f = followPick_(); const [y, m] = f.key.split('-').map(Number); return { id: f.id, y: y, m: m, current: f.key === ym_() }; }
function moneyNextId_() { return cfg_()['money:' + (MONEY_YEAR + 1)] || MONEY_NEXT_ID; }
function cfgSheet_() {
  const ss = SpreadsheetApp.openById(MONEY_ID); let sh = ss.getSheetByName(CFG_TAB);
  if (!sh) { sh = ss.insertSheet(CFG_TAB); sh.hideSheet(); try { const pr = sh.protect().setDescription('إعدادات النظام'); pr.removeEditors(pr.getEditors()); } catch (e) {} }
  return sh;
}
function linksList_() {
  CacheService.getScriptCache().remove('qaf_cfg'); const cfg = cfg_(); const f = followInfo_();
  return { cfg: cfg, active: f, moneyNext: moneyNextId_(), year: MONEY_YEAR };
}
function setLink_(p) {
  const m = String(p.url || '').match(/\/d\/([a-zA-Z0-9_-]{20,})/) || String(p.url || '').match(/^([a-zA-Z0-9_-]{30,})$/);
  if (!m) throw new Error('الرابط مو رابط شيت. انسخ الرابط من شريط العنوان بـ Google Sheets.');
  const id = m[1]; let ss;
  try { ss = SpreadsheetApp.openById(id); } catch (e) { throw new Error('ما أكدر أفتح هذا الشيت. تأكد إنه مشارك ويه الحساب اللي بيه خاص جدا.'); }
  let key;
  if (p.kind === 'follow') {
    if (!/^\d{4}-\d{2}$/.test(String(p.key || ''))) throw new Error('اختار الشهر');
    if (!ss.getSheetByName(FOLLOW_TAB)) throw new Error('هذا الملف ما بيه تبويب اسمه «' + FOLLOW_TAB + '». سمّي التبويب «' + FOLLOW_TAB + '» مثل ملف شهر 12.');
    key = 'follow:' + p.key;
  } else if (p.kind === 'money') {
    const need = ['شهر1', 'شهر2'];
    if (!ss.getSheets().some(s => need.indexOf(s.getName().replace(/\s/g, '')) >= 0)) throw new Error('هذا الملف ما بيه تبويب «شهر 1». سوّي تبويبات الأشهر مثل خاص جدا 2026.');
    key = 'money:' + (MONEY_YEAR + 1);
  } else throw new Error('نوع غير معروف');
  const sh = cfgSheet_(); const v = sh.getLastRow() > 0 ? sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues() : [];
  const i = v.findIndex(r => r[0].trim() === key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(id); else sh.appendRow([key, id]);
  CacheService.getScriptCache().remove('qaf_cfg');
  if (p.kind === 'follow') try { carryEnds_(p.key); } catch (e) {}
  return linksList_();
}


// ملف متابعة شهر معيّن (للمدير، لاختيار الشهر من الرئيسية) – مشاهدة بس بالواجهة
function followFor_(p) {
  const y = Number(p.y), m = Number(p.m); if (!y || !m) throw new Error('اختار الشهر');
  const key = y + '-' + ('0' + m).slice(-2), id = cfg_()['follow:' + key]; if (!id) return { key: key, id: '' };
  let gid = null; try { const t = SpreadsheetApp.openById(id).getSheetByName(FOLLOW_TAB); gid = t ? t.getSheetId() : null; } catch (e) {}
  return { key: key, id: id, gid: gid };
}

// ================= سجل الموظفين (يديره المالك من صفحة الرموز والملفات) =================
const STAFF_TAB = 'الموظفين';
function staffSheet_() {
  const ss = SpreadsheetApp.openById(MONEY_ID); let sh = ss.getSheetByName(STAFF_TAB);
  if (!sh) {
    sh = ss.insertSheet(STAFF_TAB); sh.hideSheet();
    sh.getRange(1, 1, 1, 6).setValues([['الاسم', 'القسم', 'الراتب الأساسي', 'ملف الشريط', 'الاسم بخاص جدا', 'الحالة']]); sh.setFrozenRows(1);
    sh.getRange(2, 1, STAFF.length, 6).setValues(STAFF.map(x => [x.n, x.dept, x.base, x.id, x.k, 'شغال']));
    try { const pr = sh.protect().setDescription('سجل الموظفين'); pr.removeEditors(pr.getEditors()); } catch (e) {}
  }
  return sh;
}
function staffAll_() {
  const c = CacheService.getScriptCache(); const hit = c.get('qaf_staff'); if (hit) return JSON.parse(hit);
  const sh = staffSheet_(); const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 7).getDisplayValues().filter(r => r[0].trim()).map(r => ({ n: r[0].trim(), dept: r[1].trim(), base: num_(r[2]), id: r[3].trim(), k: r[4].trim() || r[0].trim(), active: r[5].trim() !== 'بطل', qr: r[6].trim() })) : [];
  c.put('qaf_staff', JSON.stringify(rows), 300); return rows;
}
function staffList_() { return staffAll_().filter(x => x.active); }
function staffSave_(p) {
  const name = String(p.name || '').trim(); if (!name) throw new Error('اكتب اسم الموظف');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = staffSheet_(); CacheService.getScriptCache().remove('qaf_staff');
    const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues() : [];
    const key = String(p.oldName || name).trim(); const i = v.findIndex(r => r[0].trim() === key);
    if (p.onlyStatus) { if (i < 0) throw new Error('الموظف مو موجود'); sh.getRange(i + 2, 6).setValue(p.active ? 'شغال' : 'بطل'); CacheService.getScriptCache().remove('qaf_staff'); return staffAll_(); }
    let id = String(p.url || '').trim(); const m = id.match(/\/d\/([a-zA-Z0-9_-]{20,})/); if (m) id = m[1];
    if (!id && i >= 0) id = v[i][3];
    if (!id) throw new Error('الصق رابط شريط راتب الموظف');
    let ss; try { ss = SpreadsheetApp.openById(id); } catch (e) { throw new Error('ما أكدر أفتح ملف الشريط. تأكد إنه مشارك ويه الحساب اللي بيه خاص جدا.'); }
    if (!ss.getSheets().some(t => tabMonth_(t.getName()))) throw new Error('ملف الشريط ما بيه تبويب شهر (مثل «شهر 12»).');
    const base = num_(p.base); if (!(base > 0)) throw new Error('اكتب الراتب الأساسي (بالألف، مثلاً 600)');
    if (v.some((r, k) => k !== i && r[0].trim() === name)) throw new Error('أكو موظف بنفس الاسم');
    const row = [name, String(p.dept || '').trim(), base, id, String(p.k || name).trim(), p.active === false ? 'بطل' : 'شغال'];
    if (i >= 0) sh.getRange(i + 2, 1, 1, 6).setValues([row]); else sh.appendRow(row);
    CacheService.getScriptCache().remove('qaf_staff');
    return staffAll_();
  } finally { lock.releaseLock(); }
}
// أسماء قسم الرواتب بخاص جدا (حتى تختار منها)
function salaryNames_() {
  const d = new Date(); const m = salaryCells_(d.getFullYear(), d.getMonth() + 1); if (!m) return [];
  const out = [];
  m.k.forEach(r => { const t = String(r[0]).trim(); if (!t || /المجموع|^قسم /.test(t)) return; if (num_(r[1]) > 0 && !/ايجار|ماء|كهرباء|مبلغ الترويج|نقل|انترنت|اشتراك/.test(t)) out.push(t); });
  return out;
}

// حذف موظف نهائياً: من قائمة الموظفين + ملف شريطه للسلة + سطر راتبه بخاص جدا (الشهر الحالي بس)
function staffDel_(p) {
  const name = String(p.name || '').trim(); if (!name) throw new Error('اختار الموظف');
  if (String(p.confirm || '').trim() !== name) throw new Error('اكتب اسم الموظف بالضبط حتى ينحذف');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = staffSheet_(); CacheService.getScriptCache().remove('qaf_staff');
    const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getDisplayValues() : [];
    const i = v.findIndex(r => r[0].trim() === name); if (i < 0) throw new Error('الموظف مو موجود');
    const id = v[i][3].trim(), k = v[i][4].trim() || name;
    const out = [];
    // 1) خاص جدا: الشهر الحالي، قسم الرواتب بس (من سطر «المدير» ونازل)
    try {
      const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const m = salaryCells_(fm.y, fm.m);
      if (!m) out.push('خاص جدا: ما لكيت تبويب الشهر');
      else {
        const from = Math.max(0, m.k.findIndex(x => /^(المدير|قسم\s)/.test(x[0].trim())));
        const j = m.k.findIndex((x, n) => n > from && x[0].trim() === k);
        if (j < 0) out.push('خاص جدا: ما لكيت سطر «' + k + '»');
        else { m.tab.getRange(j + 1, 11, 1, 2).clearContent(); out.push('خاص جدا: انمسح سطر «' + k + '» (' + m.k[j][1] + ')'); }
      }
    } catch (e) { out.push('خاص جدا: ' + (e.message || e)); }
    // 2) ملف الشريط للسلة (يرجع خلال 30 يوم)
    if (id) { try { DriveApp.getFileById(id).setTrashed(true); out.push('ملف الشريط: انرمى بالسلة (يرجع خلال 30 يوم)'); }
      catch (e) { out.push('ملف الشريط: ما انحذف (يمكن مو ملك حساب خاص جدا) – احذفه يدوي'); } }
    // 3) قائمة الموظفين
    sh.deleteRow(i + 2); CacheService.getScriptCache().remove('qaf_staff');
    out.unshift('انشال ' + name + ' من البرنامج');
    return { staff: staffAll_(), log: out };
  } finally { lock.releaseLock(); }
}
// باركود كي (نص الباركود المقروء من صورة سوبر كي) بعمود G
function staffQr_(p) {
  const name = String(p.name || '').trim(), qr = String(p.qr || '').trim();
  if (qr.length > 1500) throw new Error('الباركود طويل هواية');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = staffSheet_(); if (!sh.getRange(1, 7).getValue()) sh.getRange(1, 7).setValue('باركود كي');
    const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getDisplayValues() : [];
    const i = v.findIndex(r => r[0].trim() === name); if (i < 0) throw new Error('الموظف مو موجود');
    sh.getRange(i + 2, 7).setValue("'" + qr); CacheService.getScriptCache().remove('qaf_staff');
    return staffAll_();
  } finally { lock.releaseLock(); }
}

// ================= رموز المجموعات الثلاث (يغيرها المالك من التطبيق) =================
function codes_() {
  CacheService.getScriptCache().remove('qaf_users'); const rows = userRows_();
  const end = (role, fb) => { const r = rows.find(x => GROUPS_[x.name] === role && x.active && x.pin); const p = r ? r.pin : fb; return p ? p.slice(-2) : ''; };
  return [{ which: 'admin', end: end('admin', ADMIN_PIN) }, { which: 'office', end: end('office', STAFF_PIN) }, { which: 'staff', end: end('staff', '') }];
}
function codeSet_(p) {
  const which = String(p.which || ''); const name = Object.keys(GROUPS_).find(k => GROUPS_[k] === which);
  if (!name) throw new Error('رمز غير معروف');
  const pin = String(p.pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('الرمز لازم يكون أرقام، من 4 لـ 8');
  // ما نقبل رمز مستخدم لمجموعة ثانية
  const rows = userRows_(); const cur = (role, fb) => { const r = rows.find(x => GROUPS_[x.name] === role && x.active && x.pin); return r ? r.pin : fb; };
  const others = { admin: cur('admin', ADMIN_PIN), office: cur('office', STAFF_PIN), staff: cur('staff', '') };
  Object.keys(others).forEach(k => { if (k !== which && others[k] && others[k] === pin) throw new Error('هذا الرمز مستخدم لمجموعة ثانية، اختار غيره'); });
  if (rows.some(x => !GROUPS_[x.name] && x.active && x.pin === pin)) throw new Error('هذا الرمز مستخدم، اختار غيره');
  userSave_({ name: name, role: which, pin: pin, active: true });
  return codes_();
}


// شريط راتب صاحب الرمز (مشاهدة بس) – الاسم من الرمز نفسه، مو من الطلب
function mySlip_(who, p) {
  const name = who && who.name; if (!name) throw new Error('هذا الرمز مشترك وما بيه اسم. اطلب رمز شخصي من الإدارة حتى تشوف شريطك.');
  const s = staffOf_(name, who.dept); if (!s) throw new Error('ما لكيت شريط راتب باسم ' + name + '. كول للإدارة.');
  p = p || {}; const r = slipView_(s, p.year, p.month);
  if (r.none) throw new Error('شريط شهر ' + r.m + ' بعده ما انسوى.');
  return { name: s.n, dept: s.dept, month: r.m, year: r.y, past: r.past, months: slipMonths_(s), base: r.base, add: r.add, ded: r.ded, net: r.net,
    items: r.items.map(x => ({ type: x.type, count: x.count, date: x.date, amount: x.amount, reason: x.reason, ded: x.ded })) };
}


// ================= بصمة الحضور + الإجازات =================
// الباركود على لابتوبات الإداريين يتغير كل 15 ثانية، والبصمة تنقبل بس من واي فاي الشركة (عنوان IP مسجل)
const ATT_TAB = 'الحضور', LEAVE_TAB = 'الإجازات', TZ_ = 'Asia/Baghdad';
const ATT_RULE = {
  start: 600, inOpen: 585, inClose: 780,              // 10:00، البصمة تنفتح 9:45 وتنسد 1:00
  grace: 615, graceStudio: 660, band: 15,            // سماح 10:15 (الاستوديو 11:00)، بعدها ربع ساعة بـ 5
  lateSmall: 5, lateBig: 15, absent: 25, absentSaba: 50, forgot: 1, // بالألف دينار
  endEarly: 1080, endLate: 1200                      // خروج الترويج والبرمجة 6:00، الباقي 8:00
};
const fmt_ = (d, f) => Utilities.formatDate(d, TZ_, f);
const minOf_ = (hhmm) => { const m = String(hhmm || '').match(/(\d+):(\d+)/); return m ? Number(m[1]) * 60 + Number(m[2]) : -1; };
const hhmm_ = (m) => ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2);
const h12_ = (m) => { const h = Math.floor(m / 60); return ((h % 12) || 12) + ':' + ('0' + (m % 60)).slice(-2) + (h < 12 ? ' ص' : ' م'); };
const t12_ = (t) => { const m = minOf_(t); return m < 0 ? t : h12_(m); };
function hidden_(name, head) {
  const ss = SpreadsheetApp.openById(MONEY_ID); let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.hideSheet(); sh.getRange(1, 1, 1, head.length).setValues([head]); sh.setFrozenRows(1);
    try { const pr = sh.protect().setDescription(name + ' – للنظام'); pr.removeEditors(pr.getEditors()); } catch (e) {} }
  return sh;
}
const attSheet_ = () => hidden_(ATT_TAB, ['التاريخ', 'الاسم', 'النوع', 'الوقت', 'وقت التسجيل', 'IP', 'الفرع']);
const leaveSheet_ = () => { const sh = hidden_(LEAVE_TAB, ['رقم', 'الاسم', 'من', 'إلى', 'السبب', 'الحالة', 'بواسطة', 'وقت الطلب', 'الوقت (زمنية)']); if (!String(sh.getRange(1, 9).getValue())) sh.getRange(1, 9).setValue('الوقت (زمنية)'); return sh; };
// إجازة كاملة (أيام) = موافق/عذر بدون وقت؛ الزمنية = موافق ويه وقت «HH:mm-HH:mm»
const okLv_ = (x) => x.status === 'موافق' || x.status === 'عذر';
const fullLv_ = (x) => okLv_(x) && !x.tm;
function tmsOf_(leaves, name, day) { return leaves.filter(x => x.name === name && x.tm && okLv_(x) && x.from === day).map(x => { const t = x.tm.split('-'); return { a: minOf_(t[0]), b: minOf_(t[1]) }; }).filter(t => t.b > t.a); }
function cfgSet_(key, val) {
  const sh = cfgSheet_(); const v = sh.getLastRow() ? sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues() : [];
  const i = v.findIndex(r => r[0].trim() === key);
  if (val === null) { if (i >= 0) sh.deleteRow(i + 1); }
  else if (i >= 0) sh.getRange(i + 1, 2).setValue(val); else sh.appendRow([key, val]);
  CacheService.getScriptCache().remove('qaf_cfg');
}
function attIps_() { const c = cfg_(); return Object.keys(c).filter(k => k.indexOf('att:ip:') === 0).map(k => { const v = String(c[k]).split('|'); return { ip: k.slice(7), name: v[0], by: v[1] || '', at: v[2] || '' }; }); }
// تسجيل شبكة واي فاي (الإداريين والمدير). نفس الاسم = يبدّل العنوان القديم
function attIpSave_(p, who, role) {
  if (role !== 'admin' && role !== 'office') throw new Error('تسجيل الواي فاي للإداريين والمدير بس');
  const ip = String(p.ip || '').trim(); if (!/^[\d.:a-fA-F]+$/.test(ip)) throw new Error('العنوان غلط');
  if (p.remove) { if (role !== 'admin') throw new Error('الحذف للمدير بس'); cfgSet_('att:ip:' + ip, null); return attIps_(); }
  const name = String(p.name || '').trim().replace(/\|/g, ' '); if (!name) throw new Error('اكتب اسم الشبكة (مثلاً qaf)');
  attIps_().filter(x => x.name === name && x.ip !== ip).forEach(x => cfgSet_('att:ip:' + x.ip, null));
  cfgSet_('att:ip:' + ip, [name, who.name || (role === 'admin' ? 'المدير' : 'الإداريين'), fmt_(new Date(), 'MM/dd HH:mm')].join('|'));
  return attIps_();
}
function attBranch_(ip) { ip = String(ip || '').trim(); const f = attIps_().find(x => x.ip === ip); return f ? f.name : ''; }
function attLive_() { // تاريخ بدء الخصومات (yyyy-MM-dd). فارغ = تجربة للمدير بس
  const v = String(cfg_()['att:live'] || '').replace(/^'/, '').trim(); if (!v) return '';
  let m = v.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/); if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return v;
}
function attSecret_() {
  const pr = PropertiesService.getScriptProperties(); let s = pr.getProperty('att_secret');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('att_secret', s); }
  return s;
}
const hex_ = (b) => b.map(x => ('0' + ((x + 256) % 256).toString(16)).slice(-2)).join('');
function attDayKey_(day) { return hex_(Utilities.computeHmacSha256Signature('qaf-att|' + day, attSecret_())).slice(0, 32); }
function attToken_(key, slot) { return hex_(Utilities.computeHmacSha256Signature(String(slot), key)).slice(0, 12); }
function attNeedLive_(role) { if (role !== 'admin' && !attLive_()) throw new Error('بصمة الحضور بعدها بالتجربة. انتظر الإدارة.'); }

// مفتاح اليوم للابتوب الإدارية حتى تولّد الباركود بنفسها
function attKey_(p, role) {
  if (role !== 'admin' && role !== 'office') throw new Error('الباركود يطلع بلابتوبات الإداريين بس');
  attNeedLive_(role);
  const br = attBranch_(p.ip); if (!br) throw new Error('هذا الجهاز مو على واي فاي الشركة.');
  const day = fmt_(new Date(), 'yyyy-MM-dd');
  return { key: attDayKey_(day), day: day, now: Date.now(), branch: br };
}
// قواعد الموظف حسب قسمه
function attRule_(u, day) {
  const studio = u.dept === 'الاستوديو';
  const early = u.dept === 'الترويج' || u.dept === 'البرمجة والحسابات';
  const r = { start: ATT_RULE.start, grace: studio ? ATT_RULE.graceStudio : ATT_RULE.grace, end: early ? ATT_RULE.endEarly : ATT_RULE.endLate,
    absent: /^سبا/.test(u.name) ? ATT_RULE.absentSaba : ATT_RULE.absent, own: false };
  const sh = attShiftOf_(u.name, day || fmt_(new Date(), 'yyyy-MM-dd')); // دوام خاص للموظف (من تاريخ تغييره وجاي)
  if (sh) { r.start = sh.s; r.grace = sh.s + (r.grace - ATT_RULE.start); r.end = sh.e; r.own = true; }
  return r;
}
// دوام خاص: att:shift:<الاسم> = «2027-01-02=600-1080;2027-02-01=dept» (آخر سطر تاريخه ≤ اليوم هو اللي يمشي)
function attShiftOf_(name, day) {
  const v = String(cfg_()['att:shift:' + name] || ''); if (!v) return null; let hit = null;
  v.split(';').forEach(x => { const m = x.match(/^(\d{4}-\d\d-\d\d)=(.*)$/); if (m && m[1] <= day) hit = m[2]; });
  const m = String(hit || '').match(/^(\d+)-(\d+)$/); return m ? { s: Number(m[1]), e: Number(m[2]) } : null;
}
function attShift_(p) {
  const name = String(p.name || '').trim(); if (!attPeople_().some(u => u.name === name)) throw new Error('الموظف مو موجود');
  const day = fmt_(new Date(), 'yyyy-MM-dd'); let val = 'dept';
  if (!p.reset) { const s = minOf_(p.s), e = minOf_(p.e); if (s < 0 || e < 0 || e <= s + 60) throw new Error('اكتب بداية ونهاية صحيحة'); if (s < 360 || s > 780) throw new Error('بداية الدوام لازم بين 6 الصبح و1 الظهر'); val = s + '-' + e; }
  const old = String(cfg_()['att:shift:' + name] || '').split(';').filter(x => x && x.indexOf(day + '=') !== 0);
  old.push(day + '=' + val); cfgSet_('att:shift:' + name, old.join(';'));
  if (attLive_()) try { attSyncOne_(name); } catch (e) {}
  return attBoard_();
}
function lateAmt_(min, r) { if (min <= r.grace) return 0; if (min <= r.grace + ATT_RULE.band) return ATT_RULE.lateSmall; return ATT_RULE.lateBig; }
function attWho_(who, role) {
  if (role === 'admin' && !who.name) return { name: 'المدير (تجربة)', dept: '', test: true };
  if (!who.name) throw new Error('رمزك مشترك. اطلب رمز شخصي من الإدارة.');
  return { name: who.name, dept: who.dept || '' };
}
function attPunch_(p, who, role) {
  attNeedLive_(role);
  const u = attWho_(who, role); const kind = p.kind === 'out' ? 'خروج' : 'دخول';
  const br = attBranch_(p.ip); if (!br) throw new Error('موبايلك مو على واي فاي الشركة. شغّل الواي فاي وطفي بيانات الهاتف.');
  const slot = Number(p.slot), cur = Math.floor(Date.now() / 15000);
  if (!(slot >= cur - 3 && slot <= cur + 1)) throw new Error('الباركود انتهى. امسح الباركود الجديد.');
  const day = fmt_(new Date(), 'yyyy-MM-dd');
  if (String(p.token || '') !== attToken_(attDayKey_(day), slot)) throw new Error('الباركود مو صحيح. امسح باركود البرنامج من لابتوب الإدارية.');
  if (fmt_(new Date(), 'u') === '5') throw new Error('اليوم جمعة، عطلة.');
  if (holOf_(day)) throw new Error('اليوم عطلة (' + holOf_(day) + '). البصمة متوقفة.');
  const now = new Date(), t = fmt_(now, 'HH:mm'), m = minOf_(t), r = attRule_(u);
  const tmx = tmsOf_(attData_(day, day).leaves, u.name, day);
  const inEnd = Math.max(ATT_RULE.inClose, ...tmx.filter(t => t.a <= ATT_RULE.inClose).map(t => t.b + 30)), outOpen = Math.min(r.end - 15, ...tmx.filter(t => t.b >= r.end - 15).map(t => t.a));
  if (kind === 'دخول' && (m < ATT_RULE.inOpen || m > inEnd)) throw new Error('بصمة الدخول تنفتح من ' + h12_(ATT_RULE.inOpen) + ' لحد ' + h12_(ATT_RULE.inClose) + '. بعد ' + h12_(ATT_RULE.inClose) + ' ينحسب غياب.');
  if (kind === 'خروج' && (m < outOpen || m > r.end + 120)) throw new Error('بصمة الخروج تنفتح من ' + h12_(outOpen) + ' لحد ' + h12_(r.end + 120) + '.');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = attSheet_(); const n = sh.getLastRow() - 1;
    const today = n > 0 ? sh.getRange(2, 1, n, 4).getDisplayValues().filter(x => x[0] === day && x[1] === u.name) : [];
    const had = today.find(x => x[2] === kind);
    if (had) throw new Error('بصمت ' + kind + ' اليوم الساعة ' + t12_(had[3]) + '.');
    if (kind === 'خروج' && !today.some(x => x[2] === 'دخول')) throw new Error('ماكو بصمة دخول اليوم. كلم الإدارة.');
    sh.appendRow(["'" + day, u.name, kind, "'" + t, now, String(p.ip || ''), br]);
  } finally { lock.releaseLock(); }
  let late = 0; if (kind === 'دخول') late = lateAmt_(m, r);
  notify_('boss', (kind === 'دخول' ? '🕘 ' : '🏁 ') + u.name + ' بصم ' + kind + ' ' + h12_(m) + (late ? ' · تأخير ' + late + ' الف' : ''), '#att');
  if (!u.test && attLive_()) try { attSyncOne_(u.name); } catch (e) {}
  return { kind: kind, time: t, branch: br, late: late };
}
// كل سجلات الحضور والإجازات لفترة
function attData_(from, to) {
  const sh = attSheet_(), n = sh.getLastRow() - 1;
  const punches = n > 0 ? sh.getRange(2, 1, n, 7).getDisplayValues().filter(r => r[0] >= from && r[0] <= to).map(r => ({ day: r[0], name: r[1], kind: r[2], time: r[3], br: r[6] })) : [];
  const ls = leaveSheet_(), k = ls.getLastRow() - 1;
  const leaves = k > 0 ? ls.getRange(2, 1, k, 9).getDisplayValues().map((r, i) => ({ row: i + 2, id: r[0], name: r[1], from: r[2], to: r[3], reason: r[4], status: r[5], by: r[6], at: r[7], tm: String(r[8] || '').trim() })) : [];
  return { punches: punches, leaves: leaves };
}
// الشهر الحسابي (من 28 لـ 27): شهر الشريط M يبدي 28 من الشهر اللي قبله
function attPeriod_(month, year) {
  const s = new Date(year, month - 2, 28), e = new Date(year, month - 1, 27);
  return { from: fmt_(s, 'yyyy-MM-dd'), to: fmt_(e, 'yyyy-MM-dd') };
}
function slipMonthOf_(day) { const [y, m, d] = day.split('-').map(Number); let mm = m, yy = y; if (d >= 28) { mm++; if (mm > 12) { mm = 1; yy++; } } return { m: mm, y: yy }; }
// الموظفين الخاضعين للبصمة: أصحاب الرموز الشخصية (غير المدير)
function attPeople_() {
  return userRows_().filter(u => !GROUPS_[u.name] && u.active && u.role !== 'admin' && u.role !== 'manager').map(u => ({ name: u.name, dept: u.dept || '' }));
}
// حساب الخصومات لموظف خلال فترة
function attCalc_(u, from, to, data) {
  const live = attLive_(); const r = attRule_(u);
  const nowD = fmt_(new Date(), 'yyyy-MM-dd'), nowM = minOf_(fmt_(new Date(), 'HH:mm'));
  const lv = data.leaves.filter(x => x.name === u.name && fullLv_(x));
  const offDays = {}; Object.keys(cfg_()).forEach(k => { const m = k.match(/^att:off:(\d{4}-\d\d-\d\d)$/); if (m) offDays[m[1]] = 1; });
  const onLeave = (d) => lv.some(x => d >= x.from && d <= (x.to || x.from));
  const days = []; const res = { late: [], absent: [], forgot: [], lateAmt: 0, absentAmt: 0, forgotAmt: 0, lateEach: [] };
  for (let d = new Date(from + 'T12:00:00'); fmt_(d, 'yyyy-MM-dd') <= to; d = new Date(d.getTime() + 864e5)) {
    const day = fmt_(d, 'yyyy-MM-dd'); if (day > nowD) break; if (!live || day < live) continue; const r = attRule_(u, day);
    if (fmt_(d, 'u') === '5' || onLeave(day) || offDays[day]) continue; // جمعة، إجازة، أو يوم ملغي للكل (عطل بالنت/عطلة)
    const ps = data.punches.filter(x => x.day === day && x.name === u.name);
    const inn = ps.find(x => x.kind === 'دخول'), out = ps.find(x => x.kind === 'خروج');
    // زمنية موافق عليها: وقتها بدون خصم
    const tm = tmsOf_(data.leaves, u.name, day), morn = tm.filter(t => t.a <= r.grace), tail = tm.some(t => t.b >= r.end - 15);
    const mornEnd = morn.reduce((a, t) => Math.max(a, t.b), 0);
    if (!inn) { if (morn.some(t => t.b >= r.end - 15)) continue; if (day < nowD || nowM > Math.max(ATT_RULE.inClose, mornEnd + 30)) { res.absent.push(day); res.absentAmt += r.absent; } continue; }
    const la = lateAmt_(minOf_(inn.time), mornEnd ? Object.assign({}, r, { grace: Math.max(r.grace, mornEnd) }) : r); if (la) { res.late.push(day + ' ' + inn.time); res.lateAmt += la; res.lateEach.push(la); }
    if (!out && !tail && (day < nowD || nowM > r.end + 120)) { res.forgot.push(day); res.forgotAmt += ATT_RULE.forgot; }
  }
  return res;
}
const ATT_MARK = 'بصمة تلقائي';
// مرة وحدة: إعادة مزامنة كل الشرائط بعد إلغاء يوم 12/22 (خلل بالنت)
function attResyncOnce_() {
  const pr = PropertiesService.getScriptProperties(); if (pr.getProperty('att_resync_1223')) return;
  CacheService.getScriptCache().remove('qaf_cfg');
  const r = attSyncAll_(); pr.setProperty('att_resync_1223', fmt_(new Date(), 'yyyy-MM-dd HH:mm') + ' ' + r.map(x => x.name + (x.err ? ':' + x.err : '')).join(' | ').slice(0, 8000));
}
function staffOf_(name, dept) {
  const list = staffList_(); let c = list.filter(x => x.n === name); if (!c.length) c = list.filter(x => x.n.indexOf(name + ' ') === 0 || x.k === name);
  if (c.length > 1) { const st = c.find(x => (dept === 'الاستوديو') === (x.dept === 'الاستوديو')); c = st ? [st] : c; }
  return c[0] || null;
}
// ينزّل خصومات البصمة بشريط الموظف (يمسح سطور البصمة القديمة ويكتبها من جديد)
function attSyncSlip_(u, month, year, data) {
  const s = staffOf_(u.name, u.dept); if (!s) return { name: u.name, err: 'ماكو شريط راتب' };
  const per = attPeriod_(month, year); const c = attCalc_(u, per.from, per.to, data || attData_(per.from, per.to));
  const tab = slipTab_(SpreadsheetApp.openById(s.id), month); if (!tab) return { name: u.name, err: 'ماكو تبويب شهر ' + month };
  let r = readSlip_(tab, s.base);
  const mine = []; const d = tab.getRange(1, 1, r.totRow, 6).getDisplayValues();
  d.forEach((x, i) => { if (String(x[5]).trim() === ATT_MARK) mine.push(i + 1); });
  const short = (a) => a.map(x => x.slice(5).replace('-', '/')).join('، ');
  const want = []; const cf = cfg_(); const skip = (kind, day) => !!cf['att:skip:' + s.n + ':' + day + ':' + kind]; // خصم انحذف يدوي من البرنامج = معفي، ما يرجع
  // كل خصم بسطر وحده (يومه ومبلغه)
  c.late.forEach((x, i) => { if (!skip('late', x)) want.push(['خصم تأخير', 1, short([x]), c.lateEach[i], ATT_MARK]); });
  const abs1 = c.absent.length ? c.absentAmt / c.absent.length : 0, fg1 = c.forgot.length ? c.forgotAmt / c.forgot.length : 0;
  c.absent.forEach(x => { if (!skip('absent', x)) want.push(['غياب', 1, short([x]), abs1, ATT_MARK]); });
  c.forgot.forEach(x => { if (!skip('forgot', x)) want.push(['خصم نسيان بصمة خروج', 1, short([x]), fg1, ATT_MARK]); });
  // أي خصم بصمة انكتب مرة وبعدين انحذف (من البرنامج أو من الشيت مباشرة) = معفي، ما نرجعه أبداً
  const P = PropertiesService.getScriptProperties(), pk = 'attw_' + s.id + '_' + year + '_' + month;
  const keyOf = (t, dt) => String(t).trim() + '|' + String(dt).trim();
  const have = mine.map(row => keyOf(d[row - 1][1], d[row - 1][3]));
  let written = []; try { written = JSON.parse(P.getProperty(pk) || 'null'); } catch (e) {} if (!Array.isArray(written)) written = have.slice();
  for (let i = want.length - 1; i >= 0; i--) { const k = keyOf(want[i][0], want[i][2]); if (written.indexOf(k) >= 0 && have.indexOf(k) < 0) want.splice(i, 1); }
  want.forEach(w => { const k = keyOf(w[0], w[2]); if (written.indexOf(k) < 0) written.push(k); });
  try { P.setProperty(pk, JSON.stringify(written)); } catch (e) {}
  const same = mine.length === want.length && mine.every((row, i) => { const x = d[row - 1]; return String(x[1]).trim() === want[i][0] && num_(x[4]) === want[i][3] && String(x[3]).trim() === want[i][2]; });
  if (same) return { name: u.name, ok: true, c: c };
  mine.forEach(row => tab.getRange(row, 2, 1, 5).clearContent());
  SpreadsheetApp.flush();
  for (const w of want) { r = readSlip_(tab, s.base); if (!r.free) r = slipGrow_(tab, s); if (!r.free) return { name: u.name, err: 'الشريط مليان' }; tab.getRange(r.free, 2, 1, 5).setValues([w]); SpreadsheetApp.flush(); }
  finishSlip_(s, tab, year, month);
  return { name: u.name, ok: true, c: c };
}
function attSyncOne_(name) {
  const u = attPeople_().find(x => x.name === name); if (!u || !attLive_()) return null;
  const sm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd'));
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try { return attSyncSlip_(u, sm.m, sm.y); } finally { lock.releaseLock(); }
}
function attSyncAll_() {
  if (!attLive_()) throw new Error('الخصومات بعدها ما اشتغلت (فترة تجربة).');
  const sm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const per = attPeriod_(sm.m, sm.y); const data = attData_(per.from, per.to);
  // بدون قفل عام: كل موظف ملفه منفصل، حتى ما نعطّل الوصولات والبصمات بنفس الوقت
  const res = attPeople_().map(u => { try { const x = attSyncSlip_(u, sm.m, sm.y, data); return { name: u.name, ok: !!x.ok, err: x.err || '' }; } catch (e) { return { name: u.name, err: String(e.message || e) }; } });
  // المديرة (ايلاف) بدون بصمة: نفس المزامنة ويا خاص جدا، بس بلا خصومات بصمة
  const mgr = userRows_().filter(u => u.active && u.role === 'manager').map(u => u.name);
  staffList_().filter(s => mgr.indexOf(s.n) >= 0 && s.id).forEach(s => {
    try { const tab = slipTab_(SpreadsheetApp.openById(s.id), sm.m); if (!tab) return; finishSlip_(s, tab, sm.y, sm.m); res.push({ name: s.n, ok: true, err: '' }); }
    catch (e) { res.push({ name: s.n, err: String(e.message || e) }); }
  });
  return res;
}
// صفحة الموظف
function attMe_(who, role) {
  const u = attWho_(who, role); const day = fmt_(new Date(), 'yyyy-MM-dd');
  const data = attData_(day, day); const ps = data.punches.filter(x => x.name === u.name);
  const r = attRule_(u);
  return { name: u.name, day: day, now: fmt_(new Date(), 'HH:mm'), friday: fmt_(new Date(), 'u') === '5', off: holOf_(day), live: !!attLive_(),
    inn: (ps.find(x => x.kind === 'دخول') || {}).time || '', out: (ps.find(x => x.kind === 'خروج') || {}).time || '',
    win: { inFrom: hhmm_(ATT_RULE.inOpen), inTo: hhmm_(ATT_RULE.inClose), outFrom: hhmm_(r.end - 15), outTo: hhmm_(r.end + 120), grace: hhmm_(r.grace) },
    leaves: data.leaves.filter(x => x.name === u.name).slice(-10).reverse() };
}
function leaveReq_(p, who, role) {
  attNeedLive_(role); const u = attWho_(who, role);
  const isT = p.kind === 'زمنية', ta = String(p.ta || ''), tb = String(p.tb || '');
  const from = String(p.from || ''), to = isT ? from : String(p.to || p.from || ''), reason = String(p.reason || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(from) || !/^\d{4}-\d{2}-\d{2}$/.test(to) || to < from) throw new Error('اختار التاريخ صح');
  if (isT && (!/^\d{2}:\d{2}$/.test(ta) || !/^\d{2}:\d{2}$/.test(tb) || tb <= ta)) throw new Error('اختار وقت الزمنية صح (من ساعة لساعة)');
  if (!reason) throw new Error(isT ? 'اكتب سبب الزمنية' : 'اكتب سبب الإجازة');
  const sh = leaveSheet_(); const id = (isT ? 'T' : 'L') + Date.now().toString(36);
  sh.appendRow([id, u.name, "'" + from, "'" + to, reason, 'بانتظار', '', new Date(), isT ? "'" + ta + '-' + tb : '']);
  if (isT) { notify_('boss', '⏱️ طلب زمنية: ' + u.name + ' · ' + from.slice(5).replace('-', '/') + ' · ' + h12_(minOf_(ta)) + ' ← ' + h12_(minOf_(tb)) + ' · ' + reason, '#att'); return attMe_(who, role); }
  notify_('boss', '🌴 طلب إجازة: ' + u.name + ' · ' + from.slice(5).replace('-', '/') + (to !== from ? ' ← ' + to.slice(5).replace('-', '/') : '') + ' · ' + reason, '#att');
  return attMe_(who, role);
}
function leaveDecide_(p) {
  const sh = leaveSheet_(); const n = sh.getLastRow() - 1; if (n < 1) throw new Error('ماكو طلبات');
  const v = sh.getRange(2, 1, n, 9).getDisplayValues(); const i = v.findIndex(r => r[0] === String(p.id));
  if (i < 0) throw new Error('الطلب مو موجود');
  sh.getRange(i + 2, 6, 1, 2).setValues([[p.ok ? 'موافق' : 'مرفوض', 'المدير']]);
  if (v[i][8]) notify_('name:' + v[i][1], (p.ok ? '✅ تمت الموافقة على زمنيتك ' : '❌ انرفضت زمنيتك ') + String(v[i][2]).slice(5).replace('-', '/') + ' · ' + v[i][8].split('-').map(t => h12_(minOf_(t))).join(' ← '), '#att'); else
  notify_('name:' + v[i][1], (p.ok ? '✅ تمت الموافقة على إجازتك ' : '❌ انرفضت إجازتك ') + String(v[i][2]).slice(5).replace('-', '/') + (v[i][3] && v[i][3] !== v[i][2] ? ' ← ' + String(v[i][3]).slice(5).replace('-', '/') : ''), '#att');
  if (attLive_()) try { attSyncOne_(v[i][1]); } catch (e) {}
  return attBoard_();
}
// عذر من المدير ليوم معيّن (يشيل خصمه)، أو يلغيه
function attExcuse_(p) {
  const name = String(p.name || ''), day = String(p.day || ''); if (!name || !/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('بيانات ناقصة');
  const sh = leaveSheet_();
  sh.appendRow(['E' + Date.now().toString(36), name, "'" + day, "'" + day, String(p.reason || 'عذر من المدير'), 'عذر', 'المدير', new Date()]);
  if (attLive_()) try { attSyncOne_(name); } catch (e) {}
  return attBoard_();
}
function attBoard_() {
  const day = fmt_(new Date(), 'yyyy-MM-dd'); const sm = slipMonthOf_(day); const per = attPeriod_(sm.m, sm.y);
  const data = attData_(per.from < day ? per.from : day, day);
  const people = attPeople_().map(u => {
    const ps = data.punches.filter(x => x.day === day && x.name === u.name); const r = attRule_(u);
    const inn = ps.find(x => x.kind === 'دخول'), out = ps.find(x => x.kind === 'خروج');
    const c = attCalc_(u, per.from, per.to, data), t = attCalc_(u, day, day, data);
    return { name: u.name, dept: u.dept, shift: h12_(r.start) + ' – ' + h12_(r.end), own: r.own, inn: inn ? inn.time : '', out: out ? out.time : '', br: inn ? inn.br : '', late: inn ? t.lateAmt : 0,
      today: { late: t.late, absent: t.absent, forgot: t.forgot, total: t.lateAmt + t.absentAmt + t.forgotAmt },
      onLeave: data.leaves.some(x => x.name === u.name && fullLv_(x) && day >= x.from && day <= (x.to || x.from)),
      month: { late: c.late, absent: c.absent, forgot: c.forgot, total: c.lateAmt + c.absentAmt + c.forgotAmt } };
  });
  const test = data.punches.filter(x => x.day === day && !people.some(p => p.name === x.name));
  return { day: day, now: fmt_(new Date(), 'HH:mm'), off: holOf_(day), hols: holList_(), live: attLive_(), month: sm.m, period: per, ips: attIps_(), people: people, test: test,
    pending: data.leaves.filter(x => x.status === 'بانتظار'), recent: data.leaves.filter(x => x.status !== 'بانتظار').slice(-15).reverse() };
}


// حذف خصم بصمة من البرنامج: نسجله «معفي» حتى المزامنة التلقائية ما ترجعه
const ATT_KIND_ = { 'خصم تأخير': 'late', 'غياب': 'absent', 'خصم نسيان بصمة خروج': 'forgot' };
function attExcuse_(s, it, year, month) {
  if (String(it.reason || '').trim() !== ATT_MARK) return;
  const kind = ATT_KIND_[String(it.type || '').trim()]; const m = String(it.date || '').match(/(\d{1,2})\/(\d{1,2})/); if (!kind || !m) return;
  const mm = Number(m[1]), y = mm > month ? year - 1 : year; // فترة الشهر تبدي من الشهر اللي قبله
  const day = y + '-' + ('0' + mm).slice(-2) + '-' + ('0' + Number(m[2])).slice(-2);
  cfgSet_('att:skip:' + s.n + ':' + day + ':' + kind, 'انحذف من البرنامج ' + fmt_(new Date(), 'yyyy-MM-dd HH:mm') + ' بواسطة ' + ((typeof USER_ !== 'undefined' && USER_ && USER_.name) || 'الإدارة'));
}

// ================= العطل (زر «عطلة» بالبصمة للمدير) =================
// att:off:<يوم> = عطلة للكل: البصمة تتوقف، ما ينحسب غياب/تأخير، والمتابعة تنكتب «عطلة» للعملاء الشغالين
const HOL_TXT = 'عطلة';
function holOf_(day) { const v = cfg_()['att:off:' + day]; return v === undefined ? '' : (String(v).trim() || HOL_TXT); }
function holList_() {
  const today = fmt_(new Date(), 'yyyy-MM-dd'), c = cfg_();
  return Object.keys(c).filter(k => /^att:off:\d{4}-\d\d-\d\d$/.test(k) && k.slice(8) >= today).sort().map(k => ({ day: k.slice(8), why: String(c[k] || '').trim() }));
}
function attHoliday_(p) {
  const day = String(p.day || '').trim(); if (!/^\d{4}-\d\d-\d\d$/.test(day)) throw new Error('اختار اليوم');
  const today = fmt_(new Date(), 'yyyy-MM-dd'); if (day < today) throw new Error('ما ينفع يوم فات');
  const why = String(p.why || '').trim().slice(0, 60);
  cfgSet_('att:off:' + day, why || HOL_TXT);
  const tom = fmt_(new Date(Date.now() + 864e5), 'yyyy-MM-dd'), [y, m, d] = day.split('-').map(Number);
  const when = day === today ? 'اليوم' : day === tom ? 'باچر' : 'يوم ' + m + '/' + d;
  notify_('all', '🏖️ ' + when + ' عطلة' + (why ? ' (' + why + ')' : ''), '#att');
  let marked = 0; if (day === today) marked = holMark_(day, true);
  return { list: holList_(), marked: marked };
}
function attHolidayDel_(p) {
  const day = String(p.day || '').trim(); if (!/^\d{4}-\d\d-\d\d$/.test(day)) throw new Error('اليوم غلط');
  if (cfg_()['att:off:' + day] === undefined) throw new Error('هذا اليوم مو عطلة');
  cfgSet_('att:off:' + day, null);
  const [, m, d] = day.split('-').map(Number);
  notify_('all', '📢 انلغت عطلة يوم ' + m + '/' + d + '. الدوام عادي والبصمة شغالة.', '#att');
  let un = 0; if (PropertiesService.getScriptProperties().getProperty('hol_' + day)) { un = holMark_(day, false); PropertiesService.getScriptProperties().deleteProperty('hol_' + day); }
  return { list: holList_(), unmarked: un };
}
// يكتب (أو يشيل) «عطلة» بخانة اليوم بملف المتابعة لكل عميل شغال (مو أحمر/منتهي/مسلّم)
function holMark_(day, on) {
  const ym = day.slice(0, 7), id = followIdFor_(ym); if (!id) return 0;
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(id).getSheetByName(FOLLOW_TAB); if (!sh) return 0;
    const L = lay_(sh), last = sh.getLastRow(); if (last < L.first) return 0;
    const n = last - L.first + 1, d = Number(day.slice(8)), col = dayCol_(sh, d);
    const v = sh.getRange(L.first, 1, n, L.cols).getDisplayValues(), bg = sh.getRange(L.first, 1, n, 1).getBackgrounds();
    const cur = sh.getRange(L.first, col, n, 1).getValues(); let cnt = 0;
    const out = cur.map((c, i) => {
      const r = v[i], cell = String(r[col - 1] || '');
      if (isHdr_(r) || !(String(r[0]).trim() || String(r[2]).trim())) return [c[0]];
      const ps = splitCell_(cell);
      if (!on) { if (ps.indexOf(HOL_TXT) < 0) return [c[0]]; cnt++; return [ps.filter(x => x !== HOL_TXT).join(' \\ ')]; }
      if (ps.indexOf(HOL_TXT) >= 0) return [c[0]];
      const b = String(bg[i][0] || '').toLowerCase(); if (b === '#ff0000' || b === '#e53935') return [c[0]];
      let handed = false, lastEnd = 0, lastRen = 0;
      r.slice(L.d0 - 1, L.d0 - 1 + d).forEach((x, k) => { const t = String(x); if (t.indexOf('تم تسليم الحساب') >= 0) handed = true; if (t.indexOf(END_TXT) >= 0) lastEnd = k + 1; if (/تجديد اشتراك|تعويض/.test(t)) lastRen = k + 1; });
      if (handed || (lastEnd && lastEnd < d && lastEnd > lastRen)) return [c[0]]; // منتهي قبل هاليوم أو تسلّم حسابه
      cnt++; return [ps.concat([HOL_TXT]).join(' \\ ')];
    });
    sh.getRange(L.first, col, n, 1).setValues(out);
    return cnt;
  } finally { lock.releaseLock(); }
}
// يشتغل بالخلفية: كل جمعة، وكل يوم عطلة، يكتب «عطلة» بالمتابعة مرة وحدة باليوم
function holDaily_() {
  const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), pr = PropertiesService.getScriptProperties();
  if (pr.getProperty('hol_' + day)) return;
  if (fmt_(now, 'u') !== '5' && !holOf_(day)) return;
  if (Number(fmt_(now, 'H')) < 1 || !followIdFor_(day.slice(0, 7))) return; // ملف متابعة الشهر بعده ما تجهز: نحاول بعدين
  holMark_(day, true); pr.setProperty('hol_' + day, fmt_(now, 'HH:mm'));
}

// ================= الإشعارات (جرس أعلى البرنامج) =================
// المستلم: all = الكل، boss = المدير، office = المدير والإداريين، name:X = شخص
const NOTIF_TAB = 'الإشعارات';
const notifSheet_ = () => hidden_(NOTIF_TAB, ['id', 'الوقت', 'إلى', 'النص', 'الرابط', 'مفتاح']);
function notify_(to, text, link, key) {
  try {
    const sh = notifSheet_();
    if (key) { const n = sh.getLastRow() - 1; if (n > 0 && sh.getRange(Math.max(2, sh.getLastRow() - 300), 6, Math.min(n, 301), 1).getDisplayValues().some(r => r[0] === key)) return; }
    sh.appendRow([String(Date.now()) + String(Math.floor(Math.random() * 90 + 10)), new Date(), to, text, link || '', key || '']);
    if (sh.getLastRow() > 1500) sh.deleteRows(2, 500);
    CacheService.getScriptCache().remove('qaf_notif');
    try { pushSend_(to); } catch (e) {}
  } catch (e) {}
}
// ===== Web Push (VAPID ES256) — بدون أي خدمة خارجية =====
const EC_ = (() => { try {
  const B0 = BigInt(0), B1 = BigInt(1), B2 = BigInt(2), B3 = BigInt(3), B4 = BigInt(4), B8 = BigInt(8), B255 = BigInt(255);
  const P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
  const N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
  const GX = BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296');
  const GY = BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5');
  const md = (a, m) => { const r = a % m; return r >= B0 ? r : r + m; };
  const pw = (b, e, m) => { let r = B1; b = md(b, m); while (e > B0) { if (e & B1) r = r * b % m; b = b * b % m; e >>= B1; } return r; };
  const inv = (a, m) => pw(a, m - B2, m);
  // Jacobian
  const dbl = (p) => { const [X, Y, Z] = p; if (Y === B0 || Z === B0) return [B0, B1, B0];
    const YY = Y * Y % P, S = B4 * X * YY % P, ZZ = Z * Z % P, M = B3 * (X - ZZ) * (X + ZZ) % P;
    const X3 = md(M * M - B2 * S, P), Y3 = md(M * (S - X3) - B8 * YY * YY, P), Z3 = B2 * Y * Z % P; return [X3, Y3, Z3]; };
  const add = (p, q) => { if (p[2] === B0) return q; if (q[2] === B0) return p;
    const Z1Z1 = p[2] * p[2] % P, Z2Z2 = q[2] * q[2] % P, U1 = p[0] * Z2Z2 % P, U2 = q[0] * Z1Z1 % P,
      S1 = p[1] * q[2] % P * Z2Z2 % P, S2 = q[1] * p[2] % P * Z1Z1 % P;
    if (U1 === U2) return S1 === S2 ? dbl(p) : [B0, B1, B0];
    const H = md(U2 - U1, P), R = md(S2 - S1, P), HH = H * H % P, HHH = H * HH % P, V = U1 * HH % P;
    const X3 = md(R * R - HHH - B2 * V, P), Y3 = md(R * (V - X3) - S1 * HHH, P), Z3 = p[2] * q[2] % P * H % P; return [X3, Y3, Z3]; };
  const mul = (k) => { let r = [B0, B1, B0], a = [GX, GY, B1]; while (k > B0) { if (k & B1) r = add(r, a); a = dbl(a); k >>= B1; }
    const zi = inv(r[2], P), z2 = zi * zi % P; return [r[0] * z2 % P, r[1] * z2 % P * zi % P]; };
  const b2n = (b) => b.reduce((a, x) => (a << B8) | BigInt(x & 255), B0);
  const n2b = (n, len) => { const o = []; for (let i = 0; i < len; i++) { o.unshift(Number(n & B255)); n >>= B8; } return o; };
  // RFC 6979 (k ثابت من المفتاح والرسالة — بدون عشوائية ضعيفة)
  const kOf = (d, h, hmac) => {
    const x = n2b(d, 32), hm = n2b(md(b2n(h), N), 32); let V = Array(32).fill(1), K = Array(32).fill(0);
    K = hmac(K, V.concat([0], x, hm)); V = hmac(K, V); K = hmac(K, V.concat([1], x, hm)); V = hmac(K, V);
    for (;;) { V = hmac(K, V); const k = b2n(V); if (k > B0 && k < N) return k; K = hmac(K, V.concat([0])); V = hmac(K, V); }
  };
  const sign = (d, h, hmac) => { // h = sha256 bytes
    const e = b2n(h); for (;;) { const k = kOf(d, h, hmac); const R = mul(k); const r = md(R[0], N); if (!r) continue;
      const s = md(inv(k, N) * (e + r * d), N); if (!s) continue; return n2b(r, 32).concat(n2b(s, 32)); }
  };
  const pub = (d) => { const Q = mul(d); return [4].concat(n2b(Q[0], 32), n2b(Q[1], 32)); };
  return { N: N, sign: sign, pub: pub, b2n: b2n, md: md };
  } catch (e) { return null; } // لو المحرك ما يدعم BigInt: الإشعارات تتعطل بس، والبرنامج يشتغل عادي
})();

const PUSH_TAB = 'أجهزة الإشعارات';
const pushSheet_ = () => hidden_(PUSH_TAB, ['dev', 'endpoint', 'الاسم', 'الدور', 'القسم', 'وقت التفعيل', 'آخر سحب', 'الجهاز']);
const b64u_ = (bytes) => Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
const sha_ = (str) => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
const sb_ = (a) => a.map(x => { x &= 255; return x > 127 ? x - 256 : x; });
const hmac_ = (k, v) => Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, sb_(v), sb_(k));
function vapidD_() {
  const pr = PropertiesService.getScriptProperties(); let d = pr.getProperty('vapid_d');
  if (!d) { // مفتاح خاص يتولد بالخادم نفسه ويبقى بيه
    const seed = sha_(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now());
    if (!EC_) throw new Error('الخادم ما يدعم إشعارات التلفون'); const n = EC_.md(EC_.b2n(seed), EC_.N - BigInt(1)) + BigInt(1); d = n.toString(16); pr.setProperty('vapid_d', d); pr.deleteProperty('vapid_pub');
  }
  return BigInt('0x' + d);
}
function vapidPub_() { const pr = PropertiesService.getScriptProperties(); let k = pr.getProperty('vapid_pub'); if (!k) { k = b64u_(EC_.pub(vapidD_())); pr.setProperty('vapid_pub', k); } return k; }
function vapidJwt_(aud) {
  const c = CacheService.getScriptCache(), ck = 'qaf_vj_' + aud; const hit = c.get(ck); if (hit) return hit;
  const enc = (o) => b64u_(Utilities.newBlob(JSON.stringify(o)).getBytes());
  const head = enc({ typ: 'JWT', alg: 'ES256' }) + '.' + enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'https://alqafads-creator.github.io' });
  const jwt = head + '.' + b64u_(EC_.sign(vapidD_(), sha_(head), hmac_)); c.put(ck, jwt, 6 * 3600); return jwt;
}
function pushSub_(p, who, role) {
  const ep = String(p.endpoint || ''); if (!/^https:\/\//.test(ep)) throw new Error('اشتراك غير صحيح');
  const sh = pushSheet_(), n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 2).getDisplayValues() : [];
  const i = v.findIndex(r => r[1] === ep), dev = i >= 0 ? v[i][0] : Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const row = [dev, ep, who.name || '', role, who.dept || '', new Date(), '', String(p.ua || '').slice(0, 80)];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 8).setValues([row]); else sh.appendRow(row);
  CacheService.getScriptCache().remove('qaf_push'); return dev;
}
function pushOff_(dev) { if (!dev) return; const sh = pushSheet_(), n = sh.getLastRow() - 1; if (n < 1) return; const v = sh.getRange(2, 1, n, 1).getDisplayValues(); for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === dev) sh.deleteRow(i + 2); CacheService.getScriptCache().remove('qaf_push'); }
function pushSubs_() {
  const c = CacheService.getScriptCache(), hit = c.get('qaf_push'); if (hit) return JSON.parse(hit);
  const sh = pushSheet_(), n = sh.getLastRow() - 1; const out = n > 0 ? sh.getRange(2, 1, n, 7).getDisplayValues().filter(r => r[0] && r[1]).map(r => ({ dev: r[0], ep: r[1], name: r[2], role: r[3], dept: r[4] })) : [];
  try { c.put('qaf_push', JSON.stringify(out), 300); } catch (e) {} return out;
}
// يرسل «نبضة» بدون محتوى؛ التلفون يسحب نص الإشعار من الخادم (فما يحتاج تشفير)
function pushSend_(to, only) {
  if (!EC_) return;
  if (!only) { if (!pushSubs_().some(x => notifFor_(to, { name: x.name, dept: x.dept }, x.role))) return;
    const c = CacheService.getScriptCache(), q = JSON.parse(c.get('qaf_pushq') || '[]'); if (q.indexOf(to) < 0) q.push(to); c.put('qaf_pushq', JSON.stringify(q), 3600); PUSH_PEND = true; return; }
  pushSendNow_(to, only);
}
function pushFlush_() {
  const c = CacheService.getScriptCache(), q = JSON.parse(c.get('qaf_pushq') || '[]'); if (!q.length) return 0; c.remove('qaf_pushq');
  q.forEach(to => { try { pushSendNow_(to); } catch (e) {} }); return q.length;
}
function pushSendNow_(to, only) {
  const subs = pushSubs_().filter(x => only ? x.dev === only : notifFor_(to, { name: x.name, dept: x.dept }, x.role)); if (!subs.length) return;
  const reqs = subs.map(x => { const aud = x.ep.match(/^https:\/\/[^\/]+/)[0];
    return { url: x.ep, method: 'post', muteHttpExceptions: true, payload: '', contentType: 'application/octet-stream',
      headers: { TTL: '86400', Urgency: 'high', Authorization: 'vapid t=' + vapidJwt_(aud) + ', k=' + vapidPub_() } }; });
  const res = UrlFetchApp.fetchAll(reqs); const dead = [];
  res.forEach((r, i) => { const c = r.getResponseCode(); if (c === 404 || c === 410) dead.push(subs[i].dev); });
  dead.forEach(pushOff_);
}
function pushTest_(dev) { const s = pushSubs_().find(x => x.dev === dev); if (!s) throw new Error('هذا الجهاز مو مفعّل'); CacheService.getScriptCache().put('qaf_ptest_' + dev, '1', 600); pushSend_('', dev); }
function pushPull_(dev) {
  if (!/^[0-9a-f]{40}$/.test(dev)) return []; const s = pushSubs_().find(x => x.dev === dev); if (!s) return [];
  const c = CacheService.getScriptCache(), lk = 'qaf_plast_' + dev; const last = Number(c.get(lk) || 0) || Date.now() - 15 * 60000;
  const out = [];
  if (c.get('qaf_ptest_' + dev)) { c.remove('qaf_ptest_' + dev); out.push({ id: 'test', text: '✅ إشعارات التلفون شغالة', link: '#home' }); }
  const sh = notifSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(Math.max(2, sh.getLastRow() - 40), 1, Math.min(n, 41), 5).getValues().forEach(r => { const t = r[1] instanceof Date ? r[1].getTime() : 0;
    if (t > last && String(r[3]) && notifFor_(String(r[2]), { name: s.name, dept: s.dept }, s.role)) out.push({ id: String(r[0]), text: String(r[3]), link: String(r[4] || '') }); });
  c.put(lk, String(Date.now()), 21600); return out.slice(-5);
}
function pushLast_(dev) { const s = pushSubs_().find(x => x.dev === dev); if (!s) return null; const sh = notifSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  const v = sh.getRange(Math.max(2, sh.getLastRow() - 40), 1, Math.min(n, 41), 5).getValues().filter(r => String(r[3]) && notifFor_(String(r[2]), { name: s.name, dept: s.dept }, s.role)); const r = v[v.length - 1]; return r ? { id: String(r[0]), text: String(r[3]), link: String(r[4] || '') } : null; }
const kIqd_ = (n) => Math.round(Number(n) || 0).toLocaleString('en-US');
function notifyReceipt_(d, kind) {
  const who = String(d.company || d.client || '').trim(); const staff = String(d.staff || '').trim();
  if (kind === 'جديد' || kind === 'فحص') notify_('all', '👤 تم إضافة عميل جديد: ' + who + (d.work ? ' · ' + d.work : '') + (staff ? ' · ' + staff : ''), '#clients');
  if (kind === 'تسديد') notify_('office', '💰 تسديد مديونية: ' + who + ' · ' + kIqd_(d.paid) + ' د.ع', '#debts');
  else notify_('boss', '🧾 وصل جديد: ' + who + ' · ' + kIqd_(d.paid) + ' د.ع' + (staff ? ' · ' + staff : ''), '#newcl');
}
// إشعارات تنحسب وحدها: موظف ما بصم، واشتراك ينتهي باجر
// ---- الشغل الخلفي: مؤقت Google (tick بالمشغّل) كل ٥ دقايق. إذا المؤقت مو شغال، يرجع يشتغل داخل فحص الإشعارات مثل قبل ----
function bgJobs_() { try { salaryPrepDaily_(); } catch (e) {} try { holDaily_(); } catch (e) {} try { debtZeroClean_(); } catch (e) {} try { slipMergeOnce_(); } catch (e) {} try { attResyncOnce_(); } catch (e) {} try { notifAuto_(); } catch (e) {} try { attAutoSync_(); } catch (e) {} try { slipWarm_(); } catch (e) {} try { backupWeekly_(); } catch (e) {} try { slipRoll_(); } catch (e) {} try { rollNotify_(); } catch (e) {} }
const bgOn_ = () => Number(PropertiesService.getScriptProperties().getProperty('bg_at') || 0) > Date.now() - 25 * 60000; // المؤقت كل ١٠ دقايق
// ---- نسخة احتياطية كل جمعة: خاص جدا (هالسنة + الجاية) + المتابعة + ادارة المهام ← مجلد «نسخ قاف الاحتياطية» بـ Drive. نخلي آخر 8 جمع ----
const BK_DIR = 'نسخ قاف الاحتياطية';
function backupWeekly_(force) {
  const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), pr = PropertiesService.getScriptProperties();
  if (!force && (fmt_(now, 'u') !== '5' || Number(fmt_(now, 'H')) < 3 || pr.getProperty('bk_last') === day)) return 'skip';
  if (typeof DriveApp === 'undefined') return 'no drive';
  const it = DriveApp.getFoldersByName(BK_DIR), dir = it.hasNext() ? it.next() : DriveApp.createFolder(BK_DIR);
  const ids = [[MONEY_ID, 'خاص جدا ' + MONEY_YEAR], [moneyNextId_(), 'خاص جدا ' + (MONEY_YEAR + 1)], [followId_(), 'المتابعة'], [DEBT_ID, 'ادارة المهام']];
  const done = [];
  ids.forEach(([id, n]) => { if (!id || done.some(x => x[0] === id)) return; try { DriveApp.getFileById(id).makeCopy('نسخة ' + day + ' · ' + n, dir); done.push([id, n]); } catch (e) {} });
  pr.setProperty('bk_last', day);
  // نحذف (للسلة) النسخ الأقدم من 8 أسابيع
  const old = fmt_(new Date(now.getTime() - 56 * 864e5), 'yyyy-MM-dd'), fs = dir.getFiles();
  while (fs.hasNext()) { const f = fs.next(), m = f.getName().match(/^نسخة (\d{4}-\d{2}-\d{2})/); if (m && m[1] < old) f.setTrashed(true); }
  return done.map(x => x[1]).join('، ');
}
function bgTick_() {
  PropertiesService.getScriptProperties().setProperty('bg_at', String(Date.now()));
  const t = Date.now(); bgJobs_(); try { pushFlush_(); } catch (e) {} return Date.now() - t;
}
function notifAuto_() {
  const c = CacheService.getScriptCache(); if (c.get('qaf_notif_auto')) return; c.put('qaf_notif_auto', '1', 300);
  const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), m = minOf_(fmt_(now, 'HH:mm')), fri = fmt_(now, 'u') === '5';
  try {
    const live = attLive_();
    if (live && day >= live && !fri && m >= 630 && m <= ATT_RULE.inClose) {
      const data = attData_(day, day);
      attPeople_().forEach(u => {
        const r = attRule_(u); if (m < r.grace + 15) return;
        if (data.punches.some(x => x.day === day && x.name === u.name && x.kind === 'دخول')) return;
        if (data.leaves.some(x => x.name === u.name && fullLv_(x) && day >= x.from && day <= (x.to || x.from))) return;
        notify_('boss', '⏰ ' + u.name + ' ما بصم لحد ' + h12_(r.grace + 15), '#att', 'np:' + day + ':' + u.name);
      });
    }
  } catch (e) {}
  // تنبيه «📅 اشتراك ينتهي باجر» انلغى بطلب المدير
}
function notifList_(who, role) {
  if (!bgOn_()) bgJobs_(); try { pushFlush_(); } catch (e) {} // إذا مؤقت Google شغال، الشغل الخلفي ما ينتظره الموظف
  const c = CacheService.getScriptCache(); let all = null; const hit = c.get('qaf_notif');
  if (hit) all = JSON.parse(hit);
  else {
    const sh = notifSheet_(); const n = sh.getLastRow() - 1;
    all = n > 0 ? sh.getRange(Math.max(2, sh.getLastRow() - 299), 1, Math.min(n, 300), 6).getValues().filter(r => String(r[0]) && String(r[3])).map(r => ({ id: String(r[0]), t: r[1] instanceof Date ? r[1].getTime() : (Number(String(r[0]).slice(0, 13)) || 0), to: String(r[2]), text: String(r[3]), link: String(r[4]), k: String(r[5]) })) : [];
    try { c.put('qaf_notif', JSON.stringify(all), 60); } catch (e) {}
  }
  const boss = role === 'admin' || role === 'manager', office = boss || role === 'office';
  const mine = all.filter(x => notifFor_(x.to, who, role));
  const day = Date.now() - 864e5;
  return { now: Date.now(), items: mine.filter(x => x.t > day || x.k === 'manual-pin').slice(-40).reverse().map(x => ({ id: x.id, t: x.t, text: x.text, link: x.link, pin: x.k === 'manual-pin', man: x.k.indexOf('manual') === 0 })) };
}

function notifFor_(to, who, role) {
  const boss = role === 'admin' || role === 'manager', office = boss || role === 'office';
  if (to === 'all') return true; if (to === 'boss') return boss; if (to === 'office') return office;
  if (to.indexOf('dept:') === 0) return boss || (who.dept || '') === to.slice(5);
  if (to.indexOf('name:') === 0) return !!who.name && who.name === to.slice(5);
  return false;
}
const SEEN_TAB = 'قراءة الإشعارات';
function notifSeen_(p, who) {
  const name = who.name || ''; if (!name) return; const ids = (p.ids || []).map(String).filter(x => /^\d+$/.test(x)).slice(0, 20); if (!ids.length) return;
  seenAdd_(ids, name, String(p.src || '🔔 جرس البرنامج').slice(0, 60));
}
function notifSend_(p) {
  const text = String(p.text || '').trim(); if (!text) throw new Error('اكتب نص الإشعار'); if (text.length > 400) throw new Error('النص طويل، خليه أقصر');
  const to = String(p.to || 'all'); if (!/^(all|office|dept:.+|name:.+)$/.test(to)) throw new Error('اختار لمن');
  const sh = notifSheet_(); sh.appendRow([String(Date.now()) + String(Math.floor(Math.random() * 90 + 10)), new Date(), to, '📢 ' + text, '', p.pin ? 'manual-pin' : 'manual']);
  CacheService.getScriptCache().remove('qaf_notif'); return notifSent_();
}
function notifRecipients_(to) {
  return userRows_().filter(u => !GROUPS_[u.name] && u.active).filter(u => notifFor_(to, { name: u.name, dept: u.dept || '' }, u.role)).map(u => u.name);
}
// يسجل منو شاف الإشعار ومن وين (أول مرة بس لكل شخص)
function seenAdd_(ids, name, src) {
  const sh = hidden_(SEEN_TAB, ['id', 'الاسم', 'الوقت', 'المكان']); if (!String(sh.getRange(1, 4).getValue())) sh.getRange(1, 4).setValue('المكان');
  const n = sh.getLastRow() - 1;
  const have = n > 0 ? sh.getRange(Math.max(2, sh.getLastRow() - 1500), 1, Math.min(n, 1501), 2).getDisplayValues().map(r => r[0] + '|' + r[1]) : [];
  ids.filter(id => have.indexOf(id + '|' + name) < 0).forEach(id => sh.appendRow(["'" + id, name, new Date(), src]));
}
const devName_ = (ua) => /iPhone|iPad|iPod/.test(ua) ? 'آيفون' : /Android/.test(ua) ? 'أندرويد' : 'حاسبة';
function pushSeen_(dev, id) {
  if (!/^[0-9a-f]{40}$/.test(dev) || !/^\d+$/.test(id)) return; const sh = pushSheet_(), n = sh.getLastRow() - 1; if (n < 1) return;
  const r = sh.getRange(2, 1, n, 8).getDisplayValues().find(x => x[0] === dev); if (!r || !r[2]) return;
  seenAdd_([id], r[2], '📱 إشعار التلفون · ' + devName_(r[7]));
}
function notifSent_() {
  const sh = notifSheet_(); const n = sh.getLastRow() - 1; if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, 6).getValues().filter(r => String(r[5]).indexOf('manual') === 0 && String(r[3]));
  const ss = SpreadsheetApp.openById(MONEY_ID).getSheetByName(SEEN_TAB); const k = ss ? ss.getLastRow() - 1 : 0;
  const seen = k > 0 ? ss.getRange(2, 1, k, 4).getValues() : [];
  return rows.slice(-50).reverse().map(r => { const id = String(r[0]); const rec = notifRecipients_(String(r[2])); const sr = seen.filter(x => String(x[0]).replace(/^'/, '') === id), by = sr.map(x => String(x[1]));
    const det = sr.filter(x => rec.indexOf(String(x[1])) >= 0).map(x => ({ name: String(x[1]), t: x[2] instanceof Date ? x[2].getTime() : 0, src: String(x[3] || '🔔 جرس البرنامج') }));
    return { id: id, t: r[1] instanceof Date ? r[1].getTime() : Number(id.slice(0, 13)), to: String(r[2]), text: String(r[3]).replace(/^📢 /, ''), pin: String(r[5]) === 'manual-pin',
      seen: rec.filter(x => by.indexOf(x) >= 0), notSeen: rec.filter(x => by.indexOf(x) < 0), seenD: det }; })
    .filter(x => x.pin || Date.now() - x.t < 2 * 864e5); // الجدول يعرض آخر يومين بس (والمثبّت يبقى)
}
function notifEdit_(p) {
  const sh = notifSheet_(); const n = sh.getLastRow() - 1; if (n < 1) throw new Error('ماكو إشعارات');
  const ids = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])); const i = ids.indexOf(String(p.id)); if (i < 0) throw new Error('الإشعار مو موجود');
  if (p.del) sh.deleteRow(i + 2); else sh.getRange(i + 2, 6).setValue(p.pin ? 'manual-pin' : 'manual');
  CacheService.getScriptCache().remove('qaf_notif'); return notifSent_();
}


// ---- تجديد اشتراك عميل قديم: الأحمر يصير أبيض، وانتهاء اليوم يتبدل لتجديد اشتراك ----
const splitCell_ = (v) => String(v || '').split(/\s*\\\s*/).map(x => x.trim()).filter(Boolean);
// تجديد اشتراك: السطر ينتقل لآخر قسم الموظفة (بملاحظاته وألوانه)
function moveToSecEnd_(fs, row) {
  const L = lay_(fs), v = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
  let last = row - 1; // index (0-based) لآخر سطر مكتوب بالقسم
  for (let k = row; k < v.length; k++) { if (isHdr_(v[k])) break; if (v[k].slice(0, 7).some(x => String(x).trim())) last = k; }
  if (last <= row - 1 || row < L.first) return row;
  fs.moveRows(fs.getRange(row, 1, 1, fs.getMaxColumns()), last + 2); SpreadsheetApp.flush();
  return last + 1;
}
function renewRow_(fs, row, today, tag, old, cell, U) {
  const dv = fs.getRange(row, lay_(fs).d0, 1, 31).getDisplayValues()[0];
  U.cells = []; let todayVal = null;
  dv.forEach((v, k) => {
    const day = k + 1, ps = splitCell_(v); if (ps.indexOf(END_TXT) < 0) return;
    if (day === today) todayVal = ps.map(x => x === END_TXT ? tag : x).join(' \\ ');
    else if (day > today) { U.cells.push([dayCol_(fs, day), v]); fs.getRange(row, dayCol_(fs, day)).setValue(ps.filter(x => x !== END_TXT).join(' \\ ')); }
  });
  // تاريخ الانتهاء القديم إذا بعده ما وصل، ينشال (الجديد ينحط مع أول يوم ترويج)
  const ex = String(fs.getRange(row, cols_(fs)).getDisplayValue() || '').trim(); const m = ex.match(/^(\d+)\s*[\\\/]\s*(\d+)$/);
  if (m) { const f = followInfo_(); const em = Number(m[1]), ed = Number(m[2]);
    const later = (em === f.m && ed > today) || (em !== f.m && ((em - f.m + 12) % 12) <= 6 && em !== f.m);
    if (later) { U.exp = ex; U.expCleared = true; fs.getRange(row, cols_(fs)).clearContent(); } }
  cell.setValue(todayVal !== null ? todayVal : (old ? old + ' \\ ' + tag : tag));
  if (todayVal !== null) cell.setBackground('#ffffff').setFontColor(null).setFontWeight(null);
  SpreadsheetApp.flush(); paintRowEnds_(fs, row);
}
// مربعات الانتهاء بعد آخر تجديد تبقى حمرة، واللي قبله تصير بيضة
function paintRowEnds_(fs, row) {
  const dv = fs.getRange(row, lay_(fs).d0, 1, 31).getDisplayValues()[0]; let last = 0;
  dv.forEach((v, k) => { if (splitCell_(v).some(x => x.indexOf('تجديد اشتراك') === 0)) last = k + 1; });
  dv.forEach((v, k) => { const d = k + 1; if (splitCell_(v).indexOf(END_TXT) < 0) return; const c = fs.getRange(row, dayCol_(fs, d));
    if (d > last) c.setBackground(END_BG).setFontColor('#ffffff').setFontWeight('bold'); else c.setBackground('#ffffff').setFontColor(null).setFontWeight(null); });
}

// تنزيل خصومات البصمة وحدها: أول فتح باليوم (يكمل اليوم اللي قبله)، الساعة 1 الظهر (الغياب)، 8 و10 المسا (نسيان الخروج)
// يوم 28: كل موظف ينفتحله تبويب الشهر الجديد بالراتب الاسمي (مرة وحدة لكل شهر)
function slipRoll_() {
  try {
    const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const key = 'slip_roll:' + fm.y + '-' + fm.m;
    const pr = PropertiesService.getScriptProperties(); if (pr.getProperty(key)) return;
    const c = CacheService.getScriptCache(); if (c.get('qaf_slip_roll')) return; c.put('qaf_slip_roll', '1', 300);
    let bad = 0; staffList_().forEach(s => { try { if (!slipTab_(SpreadsheetApp.openById(s.id), fm.m)) bad++; } catch (e) { bad++; } });
    if (!bad) pr.setProperty(key, fmt_(new Date(), 'yyyy-MM-dd HH:mm'));
    c.remove('qaf_slip_roll');
  } catch (e) {}
}
function attAutoSync_() {
  try {
    if (!attLive_()) return;
    const c = CacheService.getScriptCache(); if (c.get('qaf_att_auto')) return; c.put('qaf_att_auto', '1', 50);
    const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), m = minOf_(fmt_(now, 'HH:mm'));
    const phases = [['a', 0], ['b', ATT_RULE.inClose + 1], ['c', ATT_RULE.endEarly + 121], ['d', ATT_RULE.endLate + 121]].filter(x => m >= x[1]);
    const pr = PropertiesService.getScriptProperties(); const done = pr.getProperty('att_auto2') || '';
    const due = phases.filter(x => done.indexOf(day + x[0]) < 0); if (!due.length) return;
    if (c.get('qaf_att_running')) return; c.put('qaf_att_running', '1', 300);
    const res = attSyncAll_();
    if (res.some(x => x.ok)) pr.setProperty('att_auto2', due.map(x => day + x[0]).join(',') + ',' + (done.indexOf(day) >= 0 ? done : ''));
    c.remove('qaf_att_running');
  } catch (e) {}
}

// «تم تسليم الحساب» (قسم البرمجة): السطر كامل يصير أحمر، ولونه الأصلي ينحفظ بملاحظة على خانة الشركة حتى يرجع إذا انحذف
const HAND_BG = '#E53935';
function handRow_(sh, row, on) {
  const a = sh.getRange(row, 1), rg = sh.getRange(row, 1, 1, cols_(sh));
  if (on) {
    const note = String(a.getNote() || ''); if (note.indexOf('qafbg:') < 0) a.setNote('qafbg:' + (a.getBackground() || '#ffffff'));
    rg.setBackground(HAND_BG).setFontColor('#ffffff').setFontWeight('bold');
  } else {
    const m = String(a.getNote() || '').match(/qafbg:(#[0-9a-fA-F]{6})/);
    rg.setBackground(m ? m[1] : '#ffffff').setFontColor(null).setFontWeight(null); a.setNote('');
    try { paintRowEnds_(sh, row); } catch (e) {}
  }
}


// ================= جرد كاش زيونة =================
// المديرة تكتب الكاش المعدود لكل يوم، والمالك يشوف المقارنة برمز سري ثاني (ما ينحفظ بالشيت)
const CASH_TAB = 'كاش زيونة';
const cashSheet_ = () => hidden_(CASH_TAB, ['اليوم', 'المعدود', 'وقت الحفظ', 'تعديلات']);
function cashRows_() { const sh = cashSheet_(); const n = sh.getLastRow() - 1; return n > 0 ? sh.getRange(2, 1, n, 4).getDisplayValues().map((r, i) => ({ row: i + 2, day: r[0].replace(/^'/, ''), amt: num_(r[1]), at: r[2], edits: Number(r[3]) || 0 })) : []; }
const cashSettled_ = () => ''; // المحاسبة صارت بلحظة (cash_at)، مو بيوم
const cashAt_ = () => Number(PropertiesService.getScriptProperties().getProperty('cash_at') || 0);
const cashSettledOn_ = () => PropertiesService.getScriptProperties().getProperty('cash_on') || ''; // يوم المحاسبة
function cashCount_(p) {
  const day = String(p.day || ''); if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('اختار اليوم');
  const settled = cashSettled_();
  if (p.amount === undefined || p.amount === null || p.amount === '') { const r = cashRows_().find(x => x.day === day); return { day: day, amount: r ? r.amt : null, settled: settled, on: cashSettledOn_() }; }
  if (settled && day <= settled) throw new Error('هذا اليوم تمت محاسبته ويا المدير');
  const amt = Math.round(Number(p.amount)); if (!(amt >= 0)) throw new Error('اكتب المبلغ صح');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const sh = cashSheet_(); const r = cashRows_().find(x => x.day === day); const at = fmt_(new Date(), 'yyyy-MM-dd HH:mm');
    if (r) sh.getRange(r.row, 2, 1, 3).setValues([[amt, at, r.edits + 1]]); else sh.appendRow(["'" + day, amt, at, 0]);
  } finally { lock.releaseLock(); }
  return { day: day, amount: amt, settled: settled };
}
function cashHash_(x) { return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'qaf-cash|' + String(x) + '|' + attSecret_())); }
function cashGate_(p) {
  const pr = PropertiesService.getScriptProperties(); const saved = pr.getProperty('cash_secret'); const sec = String(p.secret || '');
  if (!saved) {
    if (!p.setup) return 'setup';
    if (!/^\d{4,10}$/.test(sec)) throw new Error('الرمز السري لازم يكون من 4 إلى 10 أرقام');
    pr.setProperty('cash_secret', cashHash_(sec)); return 'ok';
  }
  if (!sec) return 'locked'; // فتح الصفحة بدون رمز: مو محاولة غلط
  const c = CacheService.getScriptCache(); const f = Number(c.get('qaf_cash_fail2') || 0);
  if (f >= 5) throw new Error('محاولات غلط هواية. جرّب بعد 10 دقايق.');
  if (cashHash_(sec) !== saved) { c.put('qaf_cash_fail2', String(f + 1), 600); throw new Error('الرمز السري غلط'); }
  if (p.newSecret) { if (!/^\d{4,10}$/.test(String(p.newSecret))) throw new Error('الرمز الجديد لازم يكون من 4 إلى 10 أرقام'); pr.setProperty('cash_secret', cashHash_(p.newSecret)); }
  return 'ok';
}
// ---- الصرفيات (قاصة زيونة / أونلاين) — المدير وإيلاف ----
const EXP_TAB = 'الصرفيات', EXP_LIVE = '2026-12-13', EXP_COL = { 'قاصة': 5, 'اونلاين': 11 };
function expSheet_() {
  const ss = SpreadsheetApp.openById(MONEY_ID); let sh = ss.getSheetByName(EXP_TAB);
  if (!sh) { sh = ss.insertSheet(EXP_TAB); sh.appendRow(['وقت التسجيل', 'اليوم', 'النوع', 'الصرفية', 'المبلغ (الف)', 'سجلها', 'الملف', 'التبويب', 'السطر', 'المصدر', 'الشهر']); sh.setFrozenRows(1); try { sh.hideSheet(); } catch (e) {} }
  return sh;
}
function moneyTabYm_(ym) {
  const y = Number(ym.slice(0, 4)), m = Number(ym.slice(5, 7));
  const id = y === MONEY_YEAR ? MONEY_ID : (y === MONEY_YEAR + 1 ? moneyNextId_() : ''); if (!id) throw new Error('ملف خاص جدا لسنة ' + y + ' مو مربوط');
  const tab = SpreadsheetApp.openById(id).getSheets().find(t => t.getName().replace(/\s/g, '') === 'شهر' + m); if (!tab) throw new Error('ما لكيت تبويب «شهر ' + m + '» بخاص جدا');
  return { id: id, tab: tab };
}
function expAdd_(p, name) {
  const type = String(p.type || ''), desc = String(p.desc || '').trim(), amt = Number(p.amount) || 0;
  if (!EXP_COL[type] || !desc || !(amt > 0)) throw new Error('اختار النوع واكتب الصرفية والمبلغ');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const day = fmt_(new Date(), 'yyyy-MM-dd'), fm = slipMonthOf_(day), ym = fm.y + '-' + String(fm.m).padStart(2, '0');
    const mt = moneyTabYm_(ym), col = EXP_COL[type], n = mt.tab.getMaxRows() - 2;
    const b = mt.tab.getRange(3, col, n, 2).getDisplayValues(), foot = b.findIndex(r => /المجموع/.test(r[0]));
    let i = b.findIndex((r, k) => (foot < 0 || k < foot) && !r[0].trim() && !r[1].trim());
    if (i < 0) { if (foot < 0) throw new Error('ما بقى سطر فارغ بالصرفيات'); mt.tab.insertRowBefore(3 + foot); i = foot; }
    const k = Math.round(amt / 100) / 10; mt.tab.getRange(3 + i, col, 1, 2).setValues([[desc, k]]);
    expSheet_().appendRow([new Date(), "'" + day, type, desc, k, name || 'المدير', mt.id, mt.tab.getName(), 3 + i, 'برنامج', "'" + ym]); HS_ = null;
  } finally { lock.releaseLock(); }
}
// يقرا صرفيات تبويب الشهر؛ اللي انكتبت باليد تتسجل أول ما تنشاف (اللي قبل تشغيل الميزة = محاسبة سابقاً)
// سطر مكتوب باليد بخاص جدا: يتسجل أول ما ينشاف (وقته = وقت ما انشاف). أول فحص لتبويب بدأ قبل تشغيل الميزة = «قديم» (محاسب سابقاً)
let HS_ = null;
function handSeen_(mt, ym, type, row, desc, k) {
  const sh = expSheet_();
  if (!HS_) { HS_ = {}; const n = sh.getLastRow() - 1; if (n > 0) sh.getRange(2, 1, n, 11).getValues().forEach(r => { HS_[String(r[6]) + '|' + String(r[7]) + '|' + Number(r[8]) + '|' + String(r[2])] = { ts: r[0] && r[0].getTime ? r[0].getTime() : 0, src: String(r[9]) }; }); }
  const key = mt.id + '|' + mt.tab.getName() + '|' + row + '|' + type; if (HS_[key]) return HS_[key];
  const pr = PropertiesService.getScriptProperties(), b0 = 'hand_base:' + mt.id + '|' + mt.tab.getName(), bk = b0 + '|' + (type === 'وصل زيونة' ? 'r' : 'e');
  const per = attPeriod_(Number(ym.slice(5)), Number(ym.slice(0, 4)));
  if (HS_[bk] === undefined) { HS_[bk] = !pr.getProperty(bk) && !pr.getProperty(b0) && per.from < EXP_LIVE; pr.setProperty(bk, '1'); } // كل نوع إله علامة «قديم» بروحه
  const today = fmt_(new Date(), 'yyyy-MM-dd'), e = { ts: Date.now(), day: today, type: type, desc: desc, k: k, by: '✋ باليد', id: mt.id, tab: mt.tab.getName(), row: row, src: HS_[bk] ? 'قديم' : 'يدوي', ym: ym, isNew: true };
  sh.appendRow([new Date(e.ts), "'" + today, type, desc, k, e.by, e.id, e.tab, row, e.src, "'" + ym]); HS_[key] = Object.assign({}, e, { isNew: false }); return e;
}
function expList_(mt, ym, at) {
  const sh = expSheet_(); const n = sh.getLastRow() - 1;
  const log = n > 0 ? sh.getRange(2, 1, n, 11).getValues().map(r => ({ ts: r[0] && r[0].getTime ? r[0].getTime() : 0, day: String(r[1]).replace(/^'/, ''), type: String(r[2]), desc: String(r[3]), k: Number(r[4]) || 0, by: String(r[5]), id: String(r[6]), tab: String(r[7]), row: Number(r[8]), src: String(r[9]), ym: String(r[10]).replace(/^'/, '') })) : [];
  if (mt) Object.keys(EXP_COL).forEach(type => { let stop = false; mt.tab.getRange(3, EXP_COL[type], Math.max(1, mt.tab.getMaxRows() - 2), 2).getDisplayValues().forEach((r, i) => {
    const d = String(r[0]).trim(), k = num_(r[1]); if (stop || /المجموع/.test(d)) { stop = true; return; } if (!d || !(k > 0)) return; const e = handSeen_(mt, ym, type, 3 + i, d, k); if (e.isNew) log.push(e);
  }); });
  const mine = log.filter(e => e.ym === ym && EXP_COL[e.type] && e.src !== 'تجاهل' && !/المجموع/.test(e.desc));
  const show = (e) => ({ day: e.day, desc: e.desc, amt: Math.round(e.k * 1000), by: e.by, hand: e.src !== 'برنامج' });
  return {
    cash: mine.filter(e => e.type === 'قاصة' && e.src !== 'قديم' && !(at && e.ts <= at)).map(show),
    online: mine.filter(e => e.type === 'اونلاين').map(show),
    all: mine.map(e => ({ type: e.type, desc: e.desc, k: e.k, day: e.day, src: e.src }))
  };
}
function cashReport_(p) {
  const g = cashGate_(p); if (g === 'setup') return { setup: true }; if (g === 'locked') return { locked: true };
  if (p.settle) { // تمت المحاسبة: يمسح كل المعدود، والجرد يبدي من اليوم اللي بعده
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try { const sh = cashSheet_(); if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).clearContent(); PropertiesService.getScriptProperties().setProperties({ cash_at: String(Date.now()), cash_on: fmt_(new Date(), 'yyyy-MM-dd') }); }
    finally { lock.releaseLock(); }
  }
  const settled = cashSettled_();
  const fm0 = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd'));
  const ym = /^\d{4}-\d{2}$/.test(String(p.ym || '')) ? String(p.ym) : fm0.y + '-' + String(fm0.m).padStart(2, '0');
  const per = attPeriod_(Number(ym.slice(5)), Number(ym.slice(0, 4))); const inM = (d) => d >= per.from && d <= per.to; // شهر 12 = من 28/11 إلى 27/12
  let rows = [], times = []; logSheetsAll_().forEach(lg => { const n = lg.getLastRow() - 1; if (n < 1) return; rows = rows.concat(lg.getRange(2, 1, n, 15).getDisplayValues()); times = times.concat(lg.getRange(2, 1, n, 1).getValues().map(r => r[0] && typeof r[0].getTime === 'function' ? r[0].getTime() : 0)); }); const at = cashAt_();
  const days = {};
  rows.forEach((r, i) => {
    if (at && times[i] && times[i] <= at) return;
    const day = String(r[2]).trim(); if (!inM(day) || (settled && day <= settled)) return;
    if (String(r[3]).trim() !== 'زيونة') return;
    const type = String(r[14]).trim(); if (/ملغي|فحص/.test(type)) return;
    const paid = num_(r[11]); if (!(paid > 0)) return;
    (days[day] = days[day] || { day: day, total: 0, list: [] }).total += paid;
    days[day].list.push({ name: String(r[4] || r[5]).trim(), amt: paid, type: type });
  });
  // وصولات زيونة المكتوبة باليد بخاص جدا (مو من البرنامج) — من يوم تشغيل الميزة
  let mt = null; try { mt = moneyTabYm_(ym); } catch (e) {}
  if (mt) {
    const have = {}; rows.forEach(r => { if (String(r[3]).trim() !== 'زيونة' || /ملغي|فحص/.test(String(r[14]))) return; const k = String(r[2]).trim() + '|' + (Math.round(num_(r[11]) / 100) / 10); have[k] = (have[k] || 0) + 1; });
    const zb = mt.tab.getRange(3, 2, Math.max(1, mt.tab.getMaxRows() - 2), 3).getDisplayValues();
    let zstop = false;
    zb.forEach(r => {
      if (zstop || /المجموع/.test(String(r[0]))) { zstop = true; return; }
      const nm = String(r[0]).trim(), dm = String(r[1]).trim().match(/^(\d{1,2})\s*[\/\\]\s*(\d{1,2})$/), k1 = num_(r[2]); if (!nm || !dm || !(k1 > 0)) return;
      const mm = Number(dm[1]), dd = Number(dm[2]); const yy = Number((mm === Number(per.from.slice(5, 7)) ? per.from : per.to).slice(0, 4));
      const day = yy + '-' + String(mm).padStart(2, '0') + '-' + String(dd).padStart(2, '0'); const k = day + '|' + (Math.round(k1 * 10) / 10);
      if (have[k]) { have[k]--; return; }
      const sn = handSeen_(mt, ym, 'وصل زيونة', 3 + zb.indexOf(r), nm, k1); if (sn.src !== 'يدوي' || (at && sn.ts <= at) || !inM(day)) return;
      (days[day] = days[day] || { day: day, total: 0, list: [] }).total += k1 * 1000; days[day].list.push({ name: nm, amt: k1 * 1000, type: 'يدوي', hand: true });
    });
  }
  // الصرفيات: القاصة تنطرح من الكاش، الأونلاين تنعرض بس
  const ex = expList_(mt, ym, at); ex.cash.forEach(e => { (days[e.day] = days[e.day] || { day: e.day, total: 0, list: [] }).exp = (days[e.day].exp || 0) + e.amt; (days[e.day].exps = days[e.day].exps || []).push(e); });
  cashRows_().filter(x => inM(x.day) && !(settled && x.day <= settled)).forEach(x => { (days[x.day] = days[x.day] || { day: x.day, total: 0, list: [] }).counted = x.amt; days[x.day].edits = x.edits; days[x.day].at = x.at; });
  const list = Object.keys(days).sort().reverse().map(k => days[k]);
  const months = []; for (let i = 0; i < 6; i++) { const d = new Date(fm0.y, fm0.m - 1 - i, 1); months.push(fmt_(d, 'yyyy-MM')); }
  return { ym: ym, from: per.from, to: per.to, months: months, days: list, settled: settled, on: cashSettledOn_(), online: ex.online, onlineT: ex.online.reduce((a, e) => a + e.amt, 0) };
}


// ---- حذف سطر عميل نهائياً أو تلوين السطر كامل (المدير بس) ----
const ROW_COLORS = { white: '#ffffff', yellow: '#ffff00', red: '#ff0000' };
// نقل عميل من قسم موظفة لقسم موظفة ثانية (السطر كله ويا لونه ومتابعاته)
function followMove_(p, by) {
  const to = String(p.to || '').trim(); if (!to) throw new Error('اختار الموظفة');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row); if (!(row >= lay_(sh).first) || row > sh.getLastRow()) throw new Error('السطر مو موجود');
    const v = sh.getRange(1, 1, sh.getLastRow(), 8).getDisplayValues();
    const cur = v[row - 1];
    if (cur[0].trim() !== String(p.co || '') || cur[3].trim() !== String(p.ph || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    if (isHdr_(cur)) throw new Error('هذا سطر قسم، ما ينتقل');
    let from = ''; for (let k = row - 2; k >= 0; k--) if (isHdr_(v[k])) { from = String(v[k][4]).replace('ترويج', '').trim(); break; }
    const dep = /البرمجة/.test(to) ? 'prog' : /الاستوديو/.test(to) ? 'studio' : 'promo'; // النقل لموظفة ترويج، أو لقسم البرمجة / الاستوديو
    const h = v.findIndex(r => isHdr_(r) && hdrDept_(r[4]) === dep && (dep !== 'promo' || String(r[4]).includes(to)));
    if (h < 0) throw new Error('ما لكيت قسم «' + (dep === 'promo' ? to + ' ترويج' : to) + '» بشيت المتابعة');
    if (from === to) throw new Error('العميل أصلاً بقسم ' + to);
    let last = h; for (let k = h + 1; k < v.length; k++) { if (isHdr_(v[k])) break; if (k !== row - 1 && v[k].slice(0, 7).some(x => String(x).trim())) last = k; }
    const dest = last + 2; // يصير بعد آخر عميل بالقسم
    sh.moveRows(sh.getRange(row, 1, 1, sh.getMaxColumns()), dest); SpreadsheetApp.flush();
    const nr = row < dest ? dest - 1 : dest;
    sh.getRange(nr, 7).setValue(deptStaff_(dep, to));
    const f = followInfo_(), now = new Date();
    if (Number(fmt_(now, 'M')) === f.m) { const cell = sh.getRange(nr, dayCol_(sh, Number(fmt_(now, 'd')))); const old = String(cell.getDisplayValue() || '').trim(); const tag = 'نقل من ' + (from || '؟') + ' إلى ' + to;
      cell.setValue(old ? old + ' \\ ' + tag : tag); }
    return { row: nr, from: from, to: to };
  } finally { lock.releaseLock(); }
}
function followEdit_(a, p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row); if (!(row >= lay_(sh).first) || row > sh.getLastRow()) throw new Error('السطر مو موجود');
    const cur = sh.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(p.co || '') || cur[3].trim() !== String(p.ph || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    if (!cur[0].trim() && !cur[2].trim()) throw new Error('هذا سطر قسم، ما ينحذف');
    if (a === 'followDel') { sh.deleteRow(row); return { deleted: row }; }
    const col = ROW_COLORS[p.color]; if (!col) throw new Error('اختار اللون');
    if (p.color === 'red') prevBgSave_(cur[0], cur[3], sh.getRange(row, 1).getBackground());
    sh.getRange(row, 1, 1, cols_(sh)).setBackground(col).setFontColor(null).setFontWeight(null);
    try { sh.getRange(row, 1).setNote(''); } catch (e) {}
    return { color: col };
  } finally { lock.releaseLock(); }
}

// حذف صرفية من البرنامج: تنمسح من تبويب الشهر بخاص جدا ومن سجل الصرفيات
function expDel_(p) {
  const ym = String(p.ym || ''), type = String(p.type || ''), desc = String(p.desc || '').trim(), k = Number(p.k);
  if (!/^\d{4}-\d{2}$/.test(ym) || !EXP_COL[type] || !desc) throw new Error('صرفية غير معروفة');
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const mt = moneyTabYm_(ym), col = EXP_COL[type]; const b = mt.tab.getRange(3, col, Math.max(1, mt.tab.getMaxRows() - 2), 2).getDisplayValues();
    let i = -1; for (let j = 0; j < b.length; j++) { if (/المجموع/.test(b[j][0])) break; if (String(b[j][0]).trim() === desc && Math.abs(num_(b[j][1]) - k) < 0.01) { i = j; break; } }
    if (i < 0) throw new Error('ما لكيت هاي الصرفية بخاص جدا. حدّث الصفحة.');
    const row = 3 + i; mt.tab.getRange(row, col, 1, 2).clearContent();
    const sh = expSheet_(), n = sh.getLastRow() - 1;
    if (n > 0) { const v = sh.getRange(2, 1, n, 11).getValues(); for (let j = v.length - 1; j >= 0; j--) if (String(v[j][6]) === mt.id && String(v[j][7]) === mt.tab.getName() && Number(v[j][8]) === row && String(v[j][2]) === type) sh.deleteRow(j + 2); }
    HS_ = null; return { ok: true };
  } finally { lock.releaseLock(); }
}

// اللون اللي جان عليه السطر قبل ما يصير أحمر (حتى التعويض يرجعه)
const isRedBg_ = (b) => ['#ff0000', '#e53935'].indexOf(String(b || '').toLowerCase()) >= 0;
function prevBgSave_(co, ph, bg) { if (isRedBg_(bg)) return; try { PropertiesService.getScriptProperties().setProperty('pbg_' + String(co).trim() + '|' + String(ph).trim(), String(bg || '#ffffff')); } catch (e) {} }
function prevBgGet_(co, ph) {
  const v = PropertiesService.getScriptProperties().getProperty('pbg_' + String(co).trim() + '|' + String(ph).trim());
  if (v) return v;
  // ما محفوظ: إذا عليه مديونية بادارة المهام = أصفر، غيرها أبيض
  try {
    const ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB), n = (t) => String(t || '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/\s+/g, '');
    const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
    const owe = ds.getRange(1, 1, ds.getLastRow(), 4).getDisplayValues().some((r, k) => k >= 2 && n(r[0]) && n(r[0]) === n(co) && !/^0+([.,]0+)*\s*\$?$/.test(r[3].trim()));
    return owe ? COLOR_OWE : COLOR_OK;
  } catch (e) { return COLOR_OK; }
}

// ================= بوابة العميل =================
// العميل يفتح رابطه (رمز عشوائي) + آخر 4 أرقام من موبايله: يشوف خدماته والنواقص (يريدها/ما يحتاجها) ويكتب أهدافه بالتواريخ.
// البيانات بتبويب مخفي «البوابة» بخاص جدا، مو بشيت المتابعة.
const PORTAL_TAB = 'البوابة';
const portalSheet_ = () => hidden_(PORTAL_TAB, ['الرمز', 'الرقم', 'الشركة', 'النواقص', 'الأهداف', 'آخر تحديث']);
const PORTAL_BOSS = ['شهد', 'مريم ادارة']; // طلبات العملاء توصل الهن ويا الموظفة اللي ماسكة العميل
const PORTAL_NEEDS = {
  'حساب أعمال': 'يحمي صفحتك ويفتحلك خيارات إعلان أكثر',
  'تصاميم': 'تصاميم موحدة تخلي صفحتك احترافية وتجذب أكثر',
  'تصوير': 'صور وفيديو حقيقية لشغلك ترفع الثقة والطلبات',
  'موقع إلكتروني': 'مكان رسمي لشغلك يوصله الزبون من كوكل',
  'تطبيق': 'زبائنك يطلبون منك مباشرة من موبايلهم',
  'ترتيب الصفحة': 'معلومات وأرقام وساعات عمل واضحة تقلل الأسئلة',
  'هوية بصرية': 'شعار وألوان ثابتة تخلي اسمك يتذكر'
};
const phKey_ = (ph) => { let d = String(ph || '').replace(/\D/g, ''); if (d.indexOf('964') === 0) d = d.slice(3); return d.replace(/^0+/, '').slice(-10); };
const jparse_ = (s, d) => { try { const v = JSON.parse(s || ''); return v == null ? d : v; } catch (e) { return d; } };

function portalFind_(by, val) {
  const sh = portalSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  const v = sh.getRange(2, 1, n, 6).getValues(); const col = by === 't' ? 0 : 1;
  const i = v.findIndex(r => String(r[col]) === String(val)); if (i < 0) return null;
  const r = v[i]; return { row: i + 2, t: String(r[0]), ph: String(r[1]), co: String(r[2]), needs: jparse_(r[3], []), goals: jparse_(r[4], []) };
}
function portalSave_(o) { portalSheet_().getRange(o.row, 3, 1, 4).setValues([[o.co, JSON.stringify(o.needs), JSON.stringify(o.goals), new Date()]]); }
function portalGetOrMake_(ph, co) {
  const k = phKey_(ph); if (k.length < 7) throw new Error('رقم العميل ناقص، ما أكدر أسوي إله رابط');
  let o = portalFind_('ph', k); if (o) { if (co && o.co !== co) { o.co = co; portalSave_(o); } return o; }
  const t = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  const sh = portalSheet_(); sh.appendRow([t, "'" + k, co || '', '[]', '[]', new Date()]);
  return { row: sh.getLastRow(), t: t, ph: k, co: co || '', needs: [], goals: [] };
}

// خدمات العميل من شيت المتابعة (نفس قراءة الواجهة) + مراحلها من ملاحظات الأيام + هل سطره أحمر
const PORTAL_STEPS = [['تعويض', '🎁 تعويض', 'comp'], ['أول يوم ترويج', '🚀 أول يوم ترويج', 'first'], ['تم تسليم الحساب', '✅ تم الاستلام', 'got'], ['تم التجديد', '🔄 تجدد اشتراكك', 'renew'], ['انتهاء اشتراك', 'انتهى الاشتراك', 'end']];
const PORTAL_RED = ['#ff0000'];
function portalServices_(k) {
  const C = CacheService.getScriptCache(), ck = 'psv_' + k; const hit = C.get(ck); if (hit) return JSON.parse(hit); // دقيقتين: التحديث المتكرر ما يضغط على الخادم
  const res = portalServices0_(k); try { C.put(ck, JSON.stringify(res), 120); } catch (e) {} return res;
}
function portalServices0_(k) {
  const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB); if (!sh) return { list: [], staff: [], red: false };
  const last = sh.getLastRow(), rows = sh.getRange(1, 1, last, Math.min(sh.getLastColumn(), 45)).getDisplayValues();
  const bgs = sh.getRange(1, 1, last, 1).getBackgrounds(); const fm = followInfo_().m;
  let hi = rows.findIndex((r, i) => i < 8 && String(r[0]).trim() === 'اسم الشركة'); if (hi < 0) hi = 3;
  let di = rows[hi].findIndex(x => /^\d{1,2}\s*-\s*\d{1,2}$/.test(String(x).trim())); if (di < 0) di = 8;
  const exp = di + 31; let sec = ''; const list = [], staff = []; let n = 0, reds = 0;
  rows.forEach((r, i) => {
    if (i <= hi) return;
    if (!String(r[0]).trim() && !String(r[2]).trim() && String(r[4]).trim()) { sec = String(r[4]).replace('ترويج', '').trim(); return; }
    if (phKey_(r[3]) !== k) return;
    n++; if (PORTAL_RED.indexOf(String(bgs[i][0]).toLowerCase()) >= 0) reds++;
    const steps = [];
    for (let d = 1; d <= 31; d++) { const v = String(r[di - 1 + d] || ''); if (!v.trim()) continue;
      PORTAL_STEPS.forEach(([key, t, kk]) => { if (v.indexOf(key) >= 0) { if (kk === 'comp') { const mm = v.match(/تعويض\s*\d+\s*(يوم|أيام|ايام)?/); if (mm) t = '🎁 ' + mm[0]; } steps.push({ t: t, d: fm + '/' + d, k: kk }); } }); }
    list.push({ co: String(r[0]).trim(), work: String(r[4]).trim(), start: String(r[5]).trim(), end: String(r[exp] || '').trim(), steps: steps });
    const s = String(r[6]).trim() || sec; if (s && staff.indexOf(s) < 0) staff.push(s);
  });
  return { list: list, staff: staff, red: n > 0 && reds === n };
}

// ---- للموظفين (بعد تسجيل الدخول) ----
function portalLink_(p) { const o = portalGetOrMake_(p.ph, String(p.co || '').trim()); return { t: o.t }; }
function portalGet_(p) {
  const o = portalFind_('ph', phKey_(p.ph));
  let red = false; try { red = portalServices_(phKey_(p.ph)).red; } catch (e) {}
  return { t: o ? o.t : '', needs: o ? o.needs : [], goals: o ? o.goals : [], presets: Object.keys(PORTAL_NEEDS), red: red };
}
function portalNeed_(p, who) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const o = portalGetOrMake_(p.ph, String(p.co || '').trim());
    if (p.op === 'del') { o.needs = o.needs.filter(x => x.id !== String(p.id)); }
    else {
      const t = String(p.t || '').trim().slice(0, 60), note = String(p.note || '').trim().slice(0, 200);
      if (!t) throw new Error('اكتب النقص');
      if (o.needs.some(x => x.t === t)) throw new Error('هذا النقص مضاف قبل');
      if (o.needs.length >= 15) throw new Error('كافي نواقص لهذا العميل');
      o.needs.push({ id: String(Date.now()), t: t, note: note, by: who.name || 'الإدارة', at: fmt_(new Date(), 'yyyy-MM-dd'), ans: '', ansAt: '' });
    }
    portalSave_(o); return { needs: o.needs, goals: o.goals, t: o.t };
  } finally { lock.releaseLock(); }
}

// ---- للعميل (بدون تسجيل دخول): قبل auth_ ----
function portalPublic_(req) {
  const p = req.params || {}; const t = String(p.t || '').replace(/[^a-f0-9]/gi, '').slice(0, 40); if (!t) throw new Error('الرابط ناقص');
  const cache = CacheService.getScriptCache(), fk = 'pf_' + t;
  const rk = 'pr_' + t + '_' + Math.floor(Date.now() / 60000), rn = Number(cache.get(rk) || 0); // حد: 30 طلب بالدقيقة لكل رابط
  if (rn >= 30) throw new Error('طلبات كثيرة. انتظر دقيقة.'); cache.put(rk, String(rn + 1), 90);
  let staff = null;
  if (req.pin) { try { const w = auth_(req.pin); if (w.role !== 'slip') staff = w; } catch (e) {} }
  const o = portalFind_('t', t); if (!o) throw new Error('الرابط مو صحيح. اطلب رابط جديد من قاف.');
  if (!staff) {
    const fails = Number(cache.get(fk) || 0); if (fails >= 5) throw new Error('محاولات كثيرة. جرب بعد ساعة.');
    if (!String(p.pin4 || '').replace(/\D/g, '')) throw new Error('اكتب آخر 4 أرقام من موبايلك.');
    if (String(p.pin4 || '').replace(/\D/g, '') !== o.ph.slice(-4)) { cache.put(fk, String(fails + 1), 3600); throw new Error('الأرقام غلط. اكتب آخر 4 أرقام من موبايلك.'); }
    cache.remove(fk);
  }
  let SV = portalServices_(o.ph);
  if (SV.red && !staff) throw new Error('الرابط متوقف حالياً. تواصل ويا قاف.');
  const op = String(p.op || 'view');
  if (op !== 'view') {
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try {
      const x = portalFind_('t', t);
      if (op === 'ans') {
        const n = x.needs.find(y => y.id === String(p.id)); if (!n) throw new Error('هذا البند انشال');
        const ans = p.ans === 'yes' ? 'yes' : p.ans === 'no' ? 'no' : ''; const was = n.ans; n.ans = ans; n.ansAt = fmt_(new Date(), 'yyyy-MM-dd');
        portalSave_(x); o.needs = x.needs;
        if (ans === 'yes' && was !== 'yes' && !staff) {
          const sv = SV; const txt = '🙋 ' + (x.co || 'عميل') + ' يريد خدمة: ' + n.t + ' (من بوابة العميل)';
          sv.staff.concat(PORTAL_BOSS).filter((v, i, a) => a.indexOf(v) === i).forEach(nm => notify_('name:' + nm, txt, '#clients', 'portal-' + t + '-' + n.id + '-' + n.ansAt + '-' + nm));
        }
      } else if (op === 'goalAdd') {
        const g = String(p.g || '').trim().slice(0, 120), d = String(p.d || '').trim().slice(0, 7);
        if (!g) throw new Error('اكتب الهدف'); if (!/^\d{4}-\d{2}$/.test(d)) throw new Error('اختار الشهر');
        if (x.goals.length >= 12) throw new Error('كافي أهداف');
        x.goals.push({ id: String(Date.now()), g: g, d: d, at: fmt_(new Date(), 'yyyy-MM-dd') }); portalSave_(x); o.goals = x.goals;
      } else if (op === 'goalDel') {
        x.goals = x.goals.filter(y => y.id !== String(p.id)); portalSave_(x); o.goals = x.goals;
      } else throw new Error('طلب غير معروف');
    } finally { lock.releaseLock(); }
  }
  const sv = SV;
  return { co: o.co || (sv.list[0] && sv.list[0].co) || '', red: sv.red, services: sv.list.map(s => ({ work: s.work, start: s.start, end: s.end, steps: s.steps })),
    needs: o.needs.map(n => ({ id: n.id, t: n.t, note: n.note, ans: n.ans })), goals: o.goals, staff: !!staff };
}
