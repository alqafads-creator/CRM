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
