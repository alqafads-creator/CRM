// يشتغل بس بالنشر المباشر (بدون Loader). الرموز السرية محفوظة بإعدادات السكربت المخفية، مو بالكود:
// Apps Script ← ⚙️ إعدادات المشروع ← خصائص السكربت ← ADMIN_PIN و STAFF_PIN
const ADMIN_PIN = PropertiesService.getScriptProperties().getProperty('ADMIN_PIN') || '';
const STAFF_PIN = PropertiesService.getScriptProperties().getProperty('STAFF_PIN') || '';
// شغّل هذي مرة من الزر ▶ حتى توافق على الصلاحيات وتتأكد الخادم شغال
function test() { Logger.log(doGet().getContent()); }
