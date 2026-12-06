/**
 * QAF CRM – الملف الوحيد اللي يكون بـ Apps Script.
 * يجيب منطق الخادم (server.js) من GitHub تلقائياً، فأي تعديل يوصل بدون لصق أو نشر.
 * اكتب رموزك السرية بالسطرين تحت بس، ولا تنشرها بأي مكان.
 */
const ADMIN_PIN = 'غير_هذا_الرمز';   // رمز الإدارة
const STAFF_PIN = 'غير_هذا_الرمز_2'; // رمز الموظفين

const SRC = 'https://raw.githubusercontent.com/alqafads-creator/CRM/main/apps-script/server.js';

function load_() {
  const cache = CacheService.getScriptCache();
  let code = cache.get('qaf_src');
  if (!code) {
    const res = UrlFetchApp.fetch(SRC, { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('تعذر تحميل الخادم من GitHub');
    code = res.getContentText();
    try { cache.put('qaf_src', code, 60); } catch (e) {}
  }
  return new Function('ADMIN_PIN', 'STAFF_PIN',
    code + '\nreturn { doGet: doGet, doPost: doPost };')(ADMIN_PIN, STAFF_PIN);
}

function doGet(e)  { return load_().doGet(e); }
function doPost(e) { return load_().doPost(e); }

// هذا السطر بس حتى Google تعطي صلاحية الشيتات
function scopes_() { SpreadsheetApp.openById('x'); LockService.getScriptLock(); PropertiesService.getScriptProperties(); }

// شغّل هذي مرة وحدة من الزر ▶ حتى توافق على الصلاحيات
function test() { Logger.log(load_().doGet().getContent()); }
