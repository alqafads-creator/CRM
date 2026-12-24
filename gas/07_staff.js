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
