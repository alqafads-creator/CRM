// ================= الإشعارات (جرس أعلى البرنامج) =================
// المستلم: all = الكل، boss = المدير، office = المدير والإداريين، name:X = شخص
const NOTIF_TAB = 'الإشعارات';
const notifSheet_ = () => hidden_(NOTIF_TAB, ['id', 'الوقت', 'إلى', 'النص', 'الرابط', 'مفتاح']);
function notify_(to, text, link, key) {
  try {
    const sh = notifSheet_();
    if (key) { const n = sh.getLastRow() - 1; if (n > 0 && sh.getRange(Math.max(2, sh.getLastRow() - 300), 6, Math.min(n, 301), 1).getDisplayValues().some(r => r[0] === key)) return; }
    sh.appendRow([String(Date.now()) + String(Math.floor(Math.random() * 90 + 10)), new Date(), to, text, link || '', key || '']);
    if (sh.getLastRow() > 1500) sh.deleteRows(2, 500);
    CacheService.getScriptCache().remove('qaf_notif');
    try { pushSend_(to); } catch (e) {}
  } catch (e) {}
}