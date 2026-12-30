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
