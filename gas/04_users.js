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

