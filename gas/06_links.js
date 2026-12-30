// ================= روابط الملفات الشهرية (متابعة كل شهر + خاص جدا للسنة الجاية) =================
const CFG_TAB = 'الإعدادات';
function cfg_() {
  const c = CacheService.getScriptCache(); const hit = c.get('qaf_cfg'); if (hit) return JSON.parse(hit);
  const sh = SpreadsheetApp.openById(MONEY_ID).getSheetByName(CFG_TAB); const o = {};
  if (sh && sh.getLastRow() > 0) sh.getRange(1, 1, sh.getLastRow(), 2).getDisplayValues().forEach(r => { if (r[0]) o[r[0].trim()] = r[1].trim(); });
  c.put('qaf_cfg', JSON.stringify(o), 120); return o;
}
function ym_(d) { const t = Utilities.formatDate(d || new Date(), 'Asia/Baghdad', 'yyyy-MM'); return t; }
// ملف المتابعة: ملف الشهر الحالي إذا انربط، وإلا آخر شهر مربوط قبله، وإلا ملف 12- 2026
function followPick_() {
  const cfg = cfg_(); const now = ym_();
  // بعد «نفذ النقل» (من يوم 28): البرنامج يعتمد ملف الشهر الجاي فوراً، والشهر السابق يبقى أرشيف
  const td = new Date(), dd = Number(Utilities.formatDate(td, 'Asia/Baghdad', 'd'));
  if (dd >= 28) { const nk = Utilities.formatDate(new Date(td.getFullYear(), td.getMonth() + 1, 15), 'Asia/Baghdad', 'yyyy-MM');
    if (cfg['roll:' + nk] && cfg['follow:' + nk]) return { id: cfg['follow:' + nk], key: nk }; }
  const keys = Object.keys(cfg).filter(k => /^follow:\d{4}-\d{2}$/.test(k) && k.slice(7) <= now).sort();
  if (keys.length) { const k = keys[keys.length - 1]; return { id: cfg[k], key: k.slice(7) }; }
  return { id: FOLLOW_ID, key: '2026-12' };
}
function followId_() { return followPick_().id; }
function followInfo_() { const f = followPick_(); const [y, m] = f.key.split('-').map(Number); return { id: f.id, y: y, m: m, current: f.key === ym_() }; }
function moneyNextId_() { return cfg_()['money:' + (MONEY_YEAR + 1)] || MONEY_NEXT_ID; }
function cfgSheet_() {
  const ss = SpreadsheetApp.openById(MONEY_ID); let sh = ss.getSheetByName(CFG_TAB);
  if (!sh) { sh = ss.insertSheet(CFG_TAB); sh.hideSheet(); try { const pr = sh.protect().setDescription('إعدادات النظام'); pr.removeEditors(pr.getEditors()); } catch (e) {} }
  return sh;
}
function linksList_() {
  CacheService.getScriptCache().remove('qaf_cfg'); const cfg = cfg_(); const f = followInfo_();
  return { cfg: cfg, active: f, moneyNext: moneyNextId_(), year: MONEY_YEAR };
}
function setLink_(p) {
  const m = String(p.url || '').match(/\/d\/([a-zA-Z0-9_-]{20,})/) || String(p.url || '').match(/^([a-zA-Z0-9_-]{30,})$/);
  if (!m) throw new Error('الرابط مو رابط شيت. انسخ الرابط من شريط العنوان بـ Google Sheets.');
  const id = m[1]; let ss;
  try { ss = SpreadsheetApp.openById(id); } catch (e) { throw new Error('ما أكدر أفتح هذا الشيت. تأكد إنه مشارك ويه الحساب اللي بيه خاص جدا.'); }
  let key;
  if (p.kind === 'follow') {
    if (!/^\d{4}-\d{2}$/.test(String(p.key || ''))) throw new Error('اختار الشهر');
    if (!ss.getSheetByName(FOLLOW_TAB)) throw new Error('هذا الملف ما بيه تبويب اسمه «' + FOLLOW_TAB + '». سمّي التبويب «' + FOLLOW_TAB + '» مثل ملف شهر 12.');
    key = 'follow:' + p.key;
  } else if (p.kind === 'money') {
    const need = ['شهر1', 'شهر2'];
    if (!ss.getSheets().some(s => need.indexOf(s.getName().replace(/\s/g, '')) >= 0)) throw new Error('هذا الملف ما بيه تبويب «شهر 1». سوّي تبويبات الأشهر مثل خاص جدا 2026.');
    key = 'money:' + (MONEY_YEAR + 1);
  } else throw new Error('نوع غير معروف');
  const sh = cfgSheet_(); const v = sh.getLastRow() > 0 ? sh.getRange(1, 1, sh.getLastRow(), 1).getDisplayValues() : [];
  const i = v.findIndex(r => r[0].trim() === key);
  if (i >= 0) sh.getRange(i + 1, 2).setValue(id); else sh.appendRow([key, id]);
  CacheService.getScriptCache().remove('qaf_cfg');
  if (p.kind === 'follow') try { carryEnds_(p.key); } catch (e) {}
  return linksList_();
}


// ملف متابعة شهر معيّن (للمدير، لاختيار الشهر من الرئيسية) – مشاهدة بس بالواجهة
function followFor_(p) {
  const y = Number(p.y), m = Number(p.m); if (!y || !m) throw new Error('اختار الشهر');
  const key = y + '-' + ('0' + m).slice(-2), id = cfg_()['follow:' + key]; if (!id) return { key: key, id: '' };
  let gid = null; try { const t = SpreadsheetApp.openById(id).getSheetByName(FOLLOW_TAB); gid = t ? t.getSheetId() : null; } catch (e) {}
  return { key: key, id: id, gid: gid };
}
