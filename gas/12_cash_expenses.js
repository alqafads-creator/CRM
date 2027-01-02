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
