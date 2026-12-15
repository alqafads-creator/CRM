// ===== QAF CRM – المشغّل (يحل محل Loader) =====
// كود الخادم محفوظ داخل المشروع نفسه (خصائص السكربت + ذاكرة مؤقتة)، فما يعتمد على GitHub وقت الاستخدام.
// كل ٥ دقايق يفحص GitHub بطلب صغير؛ إذا اكو تحديث يجيبه، يفحصه، ويحفظه. إذا التحديث بيه خطأ يبقى القديم شغال.
const REPO = 'alqafads-creator/CRM';
const RAW = 'https://raw.githubusercontent.com/' + REPO + '/main/apps-script/';

function hex_(s) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8).map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function build_(s) {
  const app = new Function('ADMIN_PIN', 'STAFF_PIN', s + '\nreturn { doGet: doGet, doPost: doPost };')(ADMIN_PIN, STAFF_PIN);
  if (typeof app.doPost !== 'function' || typeof app.doGet !== 'function') throw new Error('doGet/doPost مفقود');
  return app;
}
function cachePut_(c, ver, s) {
  const o = {}; let n = 0; for (let i = 0; i < s.length; i += 40000) o['qs_' + ver.slice(0, 12) + '_' + (n++)] = s.slice(i, i + 40000);
  o.qs_meta = JSON.stringify({ v: ver.slice(0, 12), n: n });
  try { c.putAll(o, 21600); } catch (e) {}
}
// يرجع الكود المحفوظ: الذاكرة المؤقتة أولاً، بعدين خصائص السكربت، وآخر شي GitHub (أول مرة بس)
function code_() {
  const c = CacheService.getScriptCache(), meta = c.get('qs_meta');
  if (meta) { try { const m = JSON.parse(meta), keys = []; for (let i = 0; i < m.n; i++) keys.push('qs_' + m.v + '_' + i);
    const got = c.getAll(keys); if (keys.every(k => typeof got[k] === 'string')) return keys.map(k => got[k]).join(''); } catch (e) {} }
  const all = PropertiesService.getScriptProperties().getProperties();
  if (all.qs_ver) { let s = ''; for (let i = 0; i < Number(all.qs_n); i++) s += all['qs_' + i] || '';
    if (s.length === Number(all.qs_len)) { cachePut_(c, all.qs_ver, s); return s; } }
  return sync_(true);
}
// يفحص GitHub (كل ٥ دقايق كحد أقصى). force = أول مرة أو من زر ▶
function sync_(force) {
  const c = CacheService.getScriptCache(), pr = PropertiesService.getScriptProperties();
  if (!force && c.get('qs_chk')) return null; c.put('qs_chk', '1', 300);
  const get = (f) => { const r = UrlFetchApp.fetch(RAW + f + '?t=' + Date.now(), { muteHttpExceptions: true }); return r.getResponseCode() === 200 ? r.getContentText() : null; };
  const ver = String(get('version.txt') || '').trim();
  if (!/^[0-9a-f]{64}$/.test(ver)) { if (force && !pr.getProperty('qs_ver')) throw new Error('تعذر تحميل الخادم من GitHub'); return null; }
  if (ver === pr.getProperty('qs_ver')) return null;
  const s = get('server.js'); if (!s) return null;
  if (hex_(s) !== ver) return null; // GitHub بعده ما حدّث الملف كامل؛ نرجع نفحص بعد ٥ دقايق
  try { build_(s); } catch (e) { pr.setProperty('qs_err', ver.slice(0, 7) + ' · ' + new Date().toISOString() + ' · ' + e); return null; } // كود مكسور ← يبقى القديم
  const o = {}; let n = 0; for (let i = 0; i < s.length; i += 3000) o['qs_' + (n++)] = s.slice(i, i + 3000);
  const oldN = Number(pr.getProperty('qs_n') || 0);
  o.qs_n = String(n); o.qs_len = String(s.length); o.qs_ver = ver; o.qs_at = new Date().toISOString();
  pr.setProperties(o); for (let i = n; i < oldN; i++) pr.deleteProperty('qs_' + i); pr.deleteProperty('qs_err');
  cachePut_(c, ver, s); return s;
}
function app_() { return build_(code_()); }

function doGet(e) { return app_().doGet(e); }
function doPost(e) { const a = app_(); try { sync_(false); } catch (x) {} return a.doPost(e); }

// مؤقت Google كل ١٠ دقايق: الشغل الخلفي (خصومات البصمة، التنبيهات، فحص الاشتراكات) + فحص التحديثات — بدون ما ينتظره أي موظف
function tick() { try { sync_(false); } catch (e) {} app_().doPost({ __tick: true, postData: { contents: '{"action":"bgTick"}' } }); }
// زر ▶: نسخة احتياطية هسة (بدون انتظار الجمعة)
function backupNow() { try { sync_(true); } catch (e) {} Logger.log(app_().doPost({ __tick: true, postData: { contents: '{"action":"backupNow"}' } }).getContent()); }
// زر ▶ مرة وحدة: يشغّل المؤقت
function setupTick() { ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'tick').forEach(t => ScriptApp.deleteTrigger(t)); ScriptApp.newTrigger('tick').timeBased().everyMinutes(10).create(); tick(); Logger.log('المؤقت شغال ✓'); }

// هذا السطر بس حتى Google تعطي صلاحية الشيتات
function scopes_() { SpreadsheetApp.openById('x'); LockService.getScriptLock(); PropertiesService.getScriptProperties(); UrlFetchApp.fetch('x'); DriveApp.getRootFolder(); DriveApp.createFolder('x'); }

// زر ▶: يجيب آخر تحديث هسة ويتأكد الخادم شغال
function test() {
  const s = sync_(true), pr = PropertiesService.getScriptProperties();
  Logger.log(s ? 'تحدّث ✓' : 'ماكو تحديث جديد'); Logger.log('النسخة: ' + String(pr.getProperty('qs_ver')).slice(0, 7) + ' · ' + pr.getProperty('qs_at'));
  if (pr.getProperty('qs_err')) Logger.log('آخر تحديث مرفوض: ' + pr.getProperty('qs_err'));
  Logger.log(doGet().getContent());
}
