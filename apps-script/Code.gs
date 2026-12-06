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

    // 2-أ) عميل مشترك ← تحديث سطره بالمتابعة
    if (d.followRow) {
      const fs = SpreadsheetApp.openById(FOLLOW_ID).getSheetByName(FOLLOW_TAB);
      const row = Number(d.followRow);
      fs.getRange(row, 2, 1, 6).setValues([[b.short, d.client, d.phone, d.work, month + '\\' + parts[2], d.staff]]);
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
      done.push('المتابعة ← قسم ' + d.staff + '، سطر ' + newRow);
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
