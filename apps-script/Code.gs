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

    // 2) المتابعة ← آخر قسم الموظفة
    if (d.toFollow) {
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

// =====================================================================
// مكالمة الوارد اليومية – كل يوم الساعة 8 مساءً (توقيت بغداد)
//
// الإعداد مرة وحدة:
// 1) سوّ حساب Twilio واشترِ رقم يكدر يتصل (Voice)، وفعّل الاتصال بالعراق من
//    Voice ← Settings ← Geo permissions ← Iraq.
// 2) بـ Apps Script: Project Settings ← Script properties، ضيف:
//      TWILIO_SID    = Account SID
//      TWILIO_TOKEN  = Auth Token
//      TWILIO_FROM   = رقم Twilio مثل +12025550123
//      CALL_TO       = رقمك مثل +9647XXXXXXXXX
//    (الرموز تنحفظ هناك بس، مو بـ GitHub.)
// 3) شغّل testCall مرة حتى توافق على الصلاحيات وتسمع المكالمة.
// 4) شغّل setupDailyCall مرة وحدة: يسوّي المؤقت اليومي الساعة 8 مساءً.
// =====================================================================
const CALL_TZ = 'Asia/Baghdad';

function setupDailyCall() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'dailyCall').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('dailyCall').timeBased().everyDays(1).atHour(20).nearMinute(0).inTimezone(CALL_TZ).create();
  return 'تمام: المكالمة كل يوم الساعة 8 مساءً';
}

function testCall() { return dailyCall(); }

function dailyCall() {
  const r = dayIncome_(new Date());
  return twilioCall_(r.speech);
}

// يحسب وارد اليوم ومجموع الشهر من تبويب «شهر N» بملف خاص جدا (المبالغ بالألف)
function dayIncome_(now) {
  const m = Number(Utilities.formatDate(now, CALL_TZ, 'M'));
  const d = Number(Utilities.formatDate(now, CALL_TZ, 'd'));
  const ss = SpreadsheetApp.openById(MONEY_ID);
  const tab = ss.getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + m);
  const names = { zayouna: 'فرع زيونة', mansour: 'فرع المنصور', online: 'التحويلات أونلاين' };
  const day = {}, cnt = {}, month = {};
  Object.keys(BLOCKS).forEach(k => { day[k] = 0; cnt[k] = 0; month[k] = 0; });
  if (tab) {
    const last = tab.getLastRow();
    const rows = last >= 3 ? tab.getRange(3, 1, last - 2, 16).getValues() : [];
    const disp = last >= 3 ? tab.getRange(3, 1, last - 2, 16).getDisplayValues() : [];
    for (let i = 0; i < rows.length; i++) {
      if (String(disp[i][1]).trim() === 'المجموع الكلي') break;
      Object.keys(BLOCKS).forEach(k => {
        const c = BLOCKS[k].col - 1; // اسم، تاريخ، مبلغ
        const amt = num_(rows[i][c + 2]);
        if (!amt) return;
        month[k] += amt;
        const md = mdOf_(rows[i][c + 1], disp[i][c + 1]);
        if (md && md[0] === m && md[1] === d) { day[k] += amt; cnt[k]++; }
      });
    }
  }
  const total = Object.values(day).reduce((a, b) => a + b, 0);
  const mTotal = Object.values(month).reduce((a, b) => a + b, 0);
  const n = Object.values(cnt).reduce((a, b) => a + b, 0);
  const parts = ['مساء الخير. هذا تقرير وارد شركة قاف ليوم ' + d + ' شهر ' + m + '.'];
  if (!tab) parts.push('ما لكيت تبويب شهر ' + m + ' بملف خاص جدا.');
  else if (!n) parts.push('ما انسجل أي وصل اليوم.');
  else {
    parts.push('مجموع وارد اليوم ' + say_(total) + '، من ' + n + ' وصل.');
    Object.keys(BLOCKS).forEach(k => { if (cnt[k]) parts.push(names[k] + ': ' + say_(day[k]) + '، ' + cnt[k] + ' وصل.'); });
  }
  if (tab) parts.push('ومجموع وارد الشهر لحد الآن ' + say_(mTotal) + '.');
  return { day, cnt, month, total, mTotal, speech: parts.join(' ') };
}

function num_(v) {
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v || '').replace(/[٬,]/g, '').replace(/[^\d.]/g, ''));
  return isNaN(n) ? 0 : n;
}

// يرجّع [الشهر، اليوم] من خلية التاريخ (تاريخ حقيقي أو نص مثل 12/5)
function mdOf_(v, shown) {
  if (v instanceof Date) return [Number(Utilities.formatDate(v, CALL_TZ, 'M')), Number(Utilities.formatDate(v, CALL_TZ, 'd'))];
  const p = String(shown || v || '').split(/[\/\\\-]/).map(Number);
  return p.length >= 2 && p[0] && p[1] ? [p[0], p[1]] : null;
}

// المبلغ بالألف ← جملة تنقرا: 1250 ← «مليون و 250 ألف دينار»
function say_(k) {
  const dinar = Math.round(k * 1000);
  const mil = Math.floor(dinar / 1000000), th = Math.round((dinar % 1000000) / 1000);
  const out = [];
  if (mil) out.push(mil === 1 ? 'مليون' : mil === 2 ? 'مليونين' : mil + ' مليون');
  if (th) out.push(th + ' ألف');
  return (out.length ? out.join(' و ') : 'صفر') + ' دينار';
}

function twilioCall_(speech) {
  const P = PropertiesService.getScriptProperties();
  const sid = P.getProperty('TWILIO_SID'), token = P.getProperty('TWILIO_TOKEN');
  const from = P.getProperty('TWILIO_FROM'), to = P.getProperty('CALL_TO');
  if (!sid || !token || !from || !to) throw new Error('ناقص إعداد Twilio بـ Script properties');
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const say = '<Say voice="Polly.Zeina" language="arb">' + esc(speech) + '</Say>';
  const twiml = '<Response>' + say + '<Pause length="2"/><Say voice="Polly.Zeina" language="arb">أعيد التقرير.</Say>' + say + '</Response>';
  const res = UrlFetchApp.fetch('https://api.twilio.com/2010-04-01/Accounts/' + sid + '/Calls.json', {
    method: 'post',
    headers: { Authorization: 'Basic ' + Utilities.base64Encode(sid + ':' + token) },
    payload: { To: to, From: from, Twiml: twiml },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error('Twilio: ' + res.getContentText());
  return speech;
}
