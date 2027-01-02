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
