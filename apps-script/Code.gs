/**
 * لوحة إدارة قاف – الخادم (Google Apps Script)
 *
 * انسخ هذا الملف كامل إلى Apps Script بملف «خاص جدا»، وغيّر الرمزين تحت.
 * لا تحط الرموز الحقيقية بـ GitHub: هذا الملف بالمستودع بيه رموز وهمية بس.
 *
 * كل شهر جديد: غيّر FOLLOW_ID لرابط ملف المتابعة الجديد (الجزء بين /d/ و /edit)،
 * وبعدها Deploy ← Manage deployments ← Edit ← New version.
 */
const ADMIN_PIN = 'غير_هذا_الرمز';   // رمز الإدارة: يفتح كلشي
const STAFF_PIN = 'غير_هذا_الرمز_2'; // رمز الموظفين: الوصل والمتابعة والمديونية

const MONEY_ID  = '1p86cHti9zcxG6iQw2eov1vz93l6Bt4p5AOM8l7j5rIY'; // خاص جدا 2026
const FOLLOW_ID = '183bhEBNORFWyiX4NQsHvYtjth34GhjeXvp0TbqVBo3c'; // 12- 2026
const FOLLOW_TAB = 'متابعة';
const DEBT_ID   = '1rIOkKiKDk2j-VGKRHW6G-6LX5COs_Lr348uWw8t7y2s'; // ادارة مهام
const DEBT_TAB  = 'نسخة من الورقة1';

// ألوان شيت المتابعة: أصفر مطلوب فلوس، أبيض غير مطلوب، أحمر منتهي اشتراكه
const COLOR_OWE = '#ffff00', COLOR_OK = '#ffffff', COLOR_EXPIRED = '#ff0000';
const FOLLOW_COLS = 40; // A إلى AN

const BLOCKS = {
  zayouna: { col: 2,  short: 'زيونة',   pre: 'ز' }, // B:D
  mansour: { col: 8,  short: 'منصور',   pre: 'م' }, // H:J
  online:  { col: 14, short: 'اونلاين', pre: 'ا' }  // N:P
};

function doGet() {
  return out_({ ok: true, app: 'qaf-admin' });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const role = auth_(req.pin);
    const a = req.action, p = req.params || {};
    if (a === 'login') return out_({ ok: true, role: role });
    if (a === 'get') return out_({ ok: true, values: get_(role, p.id, p.range) });
    if (a === 'colors') return out_({ ok: true, colors: colors_() });
    if (a === 'tabs') { need_(role, 'admin'); return out_({ ok: true, tabs: SpreadsheetApp.openById(MONEY_ID).getSheets().map(s => s.getName()) }); }
    if (a === 'saveReceipt') return out_({ ok: true, result: saveReceipt_(p) });
    if (a === 'saveNote') return out_({ ok: true, result: saveNote_(p) });
    if (a === 'archiveSearch') return out_({ ok: true, clients: archiveSearch_(p.q) });
    if (a === 'archiveClient') return out_({ ok: true, file: archiveClient_(p.id) });
    throw new Error('طلب غير معروف');
  } catch (err) {
    return out_({ ok: false, error: String(err && err.message || err) });
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function auth_(pin) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('fails') || 0);
  if (fails >= 10) throw new Error('محاولات كثيرة. انتظر 10 دقايق.');
  pin = String(pin || '');
  if (pin && pin === ADMIN_PIN) return 'admin';
  if (pin && pin === STAFF_PIN) return 'staff';
  cache.put('fails', String(fails + 1), 600);
  throw new Error('الرمز غلط');
}

function need_(role, want) {
  if (want === 'admin' && role !== 'admin') throw new Error('هذا القسم للإدارة بس');
}

function get_(role, id, range) {
  if (id === MONEY_ID) need_(role, 'admin');
  else if (id !== FOLLOW_ID && id !== DEBT_ID) throw new Error('شيت غير مسموح');
  const m = String(range || '').match(/^'?(.+?)'?!([A-Z]+\d+:[A-Z]+\d+)$/);
  if (!m) throw new Error('نطاق غير صحيح');
  const sh = SpreadsheetApp.openById(id).getSheetByName(m[1]);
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
  const sh = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
  return sh.getRange(1, 1, sh.getLastRow(), 1).getBackgrounds().map(r => r[0]);
}

function saveNote_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
    const row = Number(p.row), day = Number(p.day);
    if (!(row > 4) || !(day >= 1 && day <= 31)) throw new Error('بيانات ناقصة');
    const cur = sh.getRange(row, 1, 1, 4).getDisplayValues()[0];
    if (cur[0].trim() !== String(p.co || '') || cur[3].trim() !== String(p.ph || '')) throw new Error('الشيت تغيّر. حدّث الصفحة وجرّب مرة ثانية.');
    const cell = sh.getRange(row, 8 + day);
    const old = String(cell.getDisplayValue() || '').trim();
    const val = old ? old + ' \\ ' + p.note : String(p.note || '');
    cell.setValue(val);
    return { value: val };
  } finally { lock.releaseLock(); }
}

function saveReceipt_(d) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const parts = String(d.iso || '').split('-').map(Number);
    if (parts.length !== 3) throw new Error('التاريخ غلط');
    const date = new Date(parts[0], parts[1] - 1, parts[2]);
    const month = parts[1];
    const b = BLOCKS[d.transfer]; if (!b) throw new Error('نوع التحويل غير معروف');
    const done = [];

    // تأكد من سطر العميل المشترك قبل ما نكتب أي شي
    if (d.followRow) {
      const cur = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB).getRange(Number(d.followRow), 1, 1, 4).getDisplayValues()[0];
      if (cur[0].trim() !== String(d.followCo || '') || cur[3].trim() !== String(d.followPh || '')) throw new Error('سطر العميل بشيت المتابعة تحرّك. حدّث الصفحة واختار العميل مرة ثانية. ما انحفظ شي.');
    }

    // 1) خاص جدا ← تبويب الشهر
    const ss = SpreadsheetApp.openById(MONEY_ID);
    const tab = ss.getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + month);
    if (!tab) throw new Error('ما لكيت تبويب «شهر ' + month + '» بملف خاص جدا');
    const first = 3, count = tab.getMaxRows() - first + 1;
    const block = tab.getRange(first, b.col, count, 3).getDisplayValues();
    const seqs = tab.getRange(first, 1, count, 1).getDisplayValues();
    const i = block.findIndex(r => r[0].trim() === '' && r[2].trim() === '');
    if (i < 0) throw new Error('ما بقى سطر فارغ بالقسم');
    const rowNo = first + i;
    tab.getRange(rowNo, b.col, 1, 3).setValues([[d.client || d.company, date, Number(d.paidK) || 0]]);
    const no = b.pre + '-' + (String(seqs[i][0]).trim() || (i + 1));
    done.push('خاص جدا ← ' + tab.getName() + '، سطر ' + rowNo);

    // 2) المتابعة: كل قسم بسطره (ترويج ← الموظفة، برمجة ← قسم البرمجة، تصميم ← قسم التصميم)
    if (d.groups && d.groups.length) {
      done.push.apply(done, followGroups_(d, b, month, parts[2]));
    } else {
      // 2-أ) عميل مشترك ← تحديث سطره بالمتابعة
      if (d.followRow) {
        const fs = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
        const row = Number(d.followRow);
        const oldWork = String(fs.getRange(row, 5).getDisplayValue() || '').trim();
        const newWork = String(d.work || '').trim();
        const work = !newWork ? oldWork : (oldWork ? oldWork + ' + ' + newWork : newWork); // إضافة بدون حذف القديم
        fs.getRange(row, 2, 1, 6).setValues([[b.short, d.client, d.phone, work, month + '\\' + parts[2], d.staff]]);
        fs.getRange(row, 1, 1, FOLLOW_COLS).setBackground(Number(d.rest) > 0 ? COLOR_OWE : COLOR_OK);
        let note = '';
        if (/ترويج/.test(String(d.work || ''))) {
          const cell = fs.getRange(row, 8 + parts[2]);
          const old = String(cell.getDisplayValue() || '').trim();
          cell.setValue(old ? old + ' \\ تجديد اشتراك' : 'تجديد اشتراك');
          note = ' + «تجديد اشتراك» بيوم ' + month + '-' + parts[2];
        }
        done.push('المتابعة ← تحديث سطر العميل ' + row + note);
      }

      // 2) المتابعة ← آخر قسم الموظفة
      if (d.toFollow && !d.followRow) {
        const fs = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
        const rows = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
        const isHdr = r => !r[0].trim() && !r[2].trim() && r[4].trim();
        const prog = d.staff === 'برمجة' || d.staff === 'تصميم';
        const h = rows.findIndex(r => isHdr(r) && (prog ? r[4].includes('البرمجة') : (r[4].includes(d.staff) && r[4].includes('ترويج'))));
        if (h < 0) throw new Error('ما لكيت قسم «' + d.staff + '» بشيت المتابعة');
        let last = h;
        for (let k = h + 1; k < rows.length; k++) { if (isHdr(rows[k])) break; if (rows[k].slice(0, 7).some(v => v.trim())) last = k; }
        const newRow = last + 2;
        fs.insertRowAfter(last + 1);
        fs.getRange(newRow, 1, 1, 7).setValues([[d.company || d.client, b.short, d.client, d.phone, d.work, month + '\\' + parts[2], d.staff]]);
        fs.getRange(newRow, 1, 1, FOLLOW_COLS).setBackground(Number(d.rest) > 0 ? COLOR_OWE : COLOR_OK);
        done.push('المتابعة ← قسم ' + d.staff + '، سطر ' + newRow);
      }
    }

    // 3) المديونية ← إذا أكو متبقي
    if (Number(d.rest) > 0) {
      const ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB);
      const vals = ds.getRange(1, 1, ds.getMaxRows(), 5).getDisplayValues();
      let lastD = 0; vals.forEach((r, k) => { if (r.some(v => v.trim())) lastD = k + 1; });
      const dr = lastD + 1;
      const restTxt = Math.round(Number(d.rest)).toLocaleString('en-US').replace(/,/g, '.');
      ds.getRange(dr, 1, 1, 5).setValues([[d.company, b.short, d.client, restTxt, ['وصل ' + no, month + '/' + parts[2], d.work, d.staff].filter(String).join(' · ')]]);
      done.push('المديونية ← سطر ' + dr);
    }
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


// ---------- المتابعة حسب الأقسام ----------
function isHdr_(r) { return !String(r[0]).trim() && !String(r[2]).trim() && String(r[4]).trim(); }
function sectionOf_(rows, rowIdx) { for (let k = rowIdx; k >= 0; k--) if (isHdr_(rows[k])) return k; return -1; }
function findSection_(rows, cat, name) {
  return rows.findIndex(r => isHdr_(r) && (cat === 'prog' ? r[4].includes('البرمجة') : cat === 'design' ? r[4].includes('التصميم') : (r[4].includes(name) && r[4].includes('ترويج'))));
}
function ensureDesign_(fs) {
  let rows = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
  if (findSection_(rows, 'design') >= 0) return;
  const anyHdr = rows.findIndex(r => isHdr_(r));
  let last = 0; rows.forEach((r, k) => { if (r.some(v => String(v).trim())) last = k + 1; });
  const at = last + 2; // سطر فارغ وبعده العنوان
  if (fs.getMaxRows() < at) fs.insertRowsAfter(fs.getMaxRows(), at - fs.getMaxRows());
  if (anyHdr >= 0) fs.getRange(anyHdr + 1, 1, 1, FOLLOW_COLS).copyFormatToRange(fs, 1, FOLLOW_COLS, at, at);
  fs.getRange(at, 5).setValue('التصميم');
}
function followGroups_(d, b, month, day) {
  const fs = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
  const out = [], color = Number(d.rest) > 0 ? COLOR_OWE : COLOR_OK, date = month + '\\' + day;
  if (d.groups.some(g => g.cat === 'design')) ensureDesign_(fs);
  // الأهداف: سطر لكل (قسم، موظفة)
  const targets = [];
  d.groups.forEach(g => {
    if (g.cat === 'promo') (g.staff || []).forEach(n => targets.push({ cat: 'promo', name: n, work: g.work, label: n }));
    else targets.push({ cat: g.cat, name: '', work: g.work, label: g.cat === 'prog' ? 'برمجة' : 'تصميم' });
  });
  // عميل قديم: نحدّث سطره إذا القسم نفسه
  let usedOld = false;
  if (d.followRow) {
    const rows = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
    const sec = sectionOf_(rows, Number(d.followRow) - 1);
    const t = targets.find(t => findSection_(rows, t.cat, t.name) === sec);
    if (t) {
      const row = Number(d.followRow);
      const oldWork = String(fs.getRange(row, 5).getDisplayValue() || '').trim();
      const work = oldWork ? oldWork + ' + ' + t.work : t.work;
      fs.getRange(row, 2, 1, 6).setValues([[b.short, d.client, d.phone, work, date, t.label]]);
      fs.getRange(row, 1, 1, FOLLOW_COLS).setBackground(color);
      let note = '';
      if (t.cat === 'promo') {
        const cell = fs.getRange(row, 8 + day); const old = String(cell.getDisplayValue() || '').trim();
        cell.setValue(old ? old + ' \\ تجديد اشتراك' : 'تجديد اشتراك'); note = ' + تجديد اشتراك';
      }
      out.push('المتابعة ← تحديث سطر العميل ' + row + note); t.done = true; usedOld = true;
    }
  }
  targets.filter(t => !t.done).forEach(t => {
    const rows = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
    const h = findSection_(rows, t.cat, t.name);
    if (h < 0) { out.push('ما لكيت قسم «' + (t.name || t.label) + '» بالمتابعة'); return; }
    let last = h;
    for (let k = h + 1; k < rows.length; k++) { if (isHdr_(rows[k])) break; if (rows[k].slice(0, 7).some(v => String(v).trim())) last = k; }
    const newRow = last + 2;
    fs.insertRowAfter(last + 1);
    fs.getRange(newRow, 1, 1, 7).setValues([[d.company || d.client, b.short, d.client, d.phone, t.work, date, t.label]]);
    fs.getRange(newRow, 1, 1, FOLLOW_COLS).setBackground(color);
    out.push('المتابعة ← قسم ' + (t.cat === 'promo' ? t.name : t.label) + '، سطر ' + newRow);
  });
  return out;
}
