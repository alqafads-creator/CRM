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
