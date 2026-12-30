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
  try { log = []; logSheetsAll_().forEach(sh => { if (sh.getLastRow() > 1) log = log.concat(sh.getRange(2, 1, sh.getLastRow() - 1, 18).getValues()); }); if (log.length) log = log.filter(r => String(r[2]) === String(p.iso)); } catch (e) {}
  const used = new Set();
  out.forEach(o => {
    const j = log.findIndex((r, ix) => !used.has(ix) && r[3] === o.br && (String(r[4]).trim() === o.name || String(r[5]).trim() === o.name));
    if (j >= 0) { used.add(j); const r = log[j]; let items = []; try { items = JSON.parse(r[8] || '[]'); } catch (e) {}
      o.pr = isPrinted_(r);
      o.inv = { no: r[1], client: r[4], company: r[5], phone: r[6], work: r[7], items: items, total: r[9], disc: r[10], paid: r[11], rest: r[12], staff: r[13], kind: r[14] }; }
  });
  // وصولات فحص مجانية (ما إلها سطر بخاص جدا)
  log.forEach((r, ix) => { if (!used.has(ix) && r[14] === 'فحص') out.push({ br: r[3], name: r[4] || r[5], paidK: 0, free: true, pr: isPrinted_(r), inv: { no: r[1], client: r[4], company: r[5], phone: r[6], work: r[7], items: [], total: 0, disc: 0, paid: 0, rest: 0, staff: r[13], kind: r[14] } }); });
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

// ---- جرد الوصولات = الوصولات المطبوعة بس. الطباعة تنسجل بعمود «وقت الطباعة» (R) بسجل الوصولات ----
// الوصولات المحفوظة قبل تشغيل هالميزة تنحسب مطبوعة
const PRINT_FROM = new Date('2026-12-30T12:30:00+03:00');
function isPrinted_(r) { return !!r[17] || (r[0] instanceof Date && r[0].getTime() < PRINT_FROM.getTime()); }
function recPrinted_(p, who) {
  const no = String(p.no || '').trim(), iso = String(p.iso || '').trim(); if (!/^[^ ]+-\d+$/.test(no)) return { ok: false };
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const shs = logSheetsAll_();
    for (let k = shs.length - 1; k >= 0; k--) {
      const sh = shs[k], n = sh.getLastRow() - 1; if (n < 1) continue;
      const v = sh.getRange(2, 1, n, 3).getDisplayValues();
      for (let i = v.length - 1; i >= 0; i--) {
        if (String(v[i][1]).trim() !== no || (iso && String(v[i][2]).trim() !== iso)) continue;
        if (sh.getRange(1, 18).getValue() !== 'وقت الطباعة') sh.getRange(1, 18).setValue('وقت الطباعة').setBackground('#2D3740').setFontColor('#ffffff').setFontWeight('bold');
        const c = sh.getRange(i + 2, 18); if (!c.getValue()) c.setValue(new Date()).setNumberFormat('yyyy/MM/dd HH:mm');
        return { ok: true };
      }
    }
    return { ok: false };
  } finally { lock.releaseLock(); }
}
