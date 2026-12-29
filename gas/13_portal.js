// ================= بوابة العميل =================
// العميل يفتح رابطه (رمز عشوائي) + آخر 4 أرقام من موبايله: يشوف خدماته والنواقص (يريدها/ما يحتاجها) ويكتب أهدافه بالتواريخ.
// البيانات بتبويب مخفي «البوابة» بخاص جدا، مو بشيت المتابعة.
const PORTAL_TAB = 'البوابة';
const portalSheet_ = () => hidden_(PORTAL_TAB, ['الرمز', 'الرقم', 'الشركة', 'النواقص', 'الأهداف', 'آخر تحديث']);
const PORTAL_BOSS = ['شهد', 'مريم ادارة']; // طلبات العملاء توصل الهن ويا الموظفة اللي ماسكة العميل
const PORTAL_NEEDS = {
  'حساب أعمال': 'يحمي صفحتك ويفتحلك خيارات إعلان أكثر',
  'تصاميم': 'تصاميم موحدة تخلي صفحتك احترافية وتجذب أكثر',
  'تصوير': 'صور وفيديو حقيقية لشغلك ترفع الثقة والطلبات',
  'موقع إلكتروني': 'مكان رسمي لشغلك يوصله الزبون من كوكل',
  'تطبيق': 'زبائنك يطلبون منك مباشرة من موبايلهم',
  'ترتيب الصفحة': 'معلومات وأرقام وساعات عمل واضحة تقلل الأسئلة',
  'هوية بصرية': 'شعار وألوان ثابتة تخلي اسمك يتذكر'
};
const phKey_ = (ph) => { let d = String(ph || '').replace(/\D/g, ''); if (d.indexOf('964') === 0) d = d.slice(3); return d.replace(/^0+/, '').slice(-10); };
const jparse_ = (s, d) => { try { const v = JSON.parse(s || ''); return v == null ? d : v; } catch (e) { return d; } };

function portalFind_(by, val) {
  const sh = portalSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  const v = sh.getRange(2, 1, n, 6).getValues(); const col = by === 't' ? 0 : 1;
  const i = v.findIndex(r => String(r[col]) === String(val)); if (i < 0) return null;
  const r = v[i]; return { row: i + 2, t: String(r[0]), ph: String(r[1]), co: String(r[2]), needs: jparse_(r[3], []), goals: jparse_(r[4], []) };
}
function portalSave_(o) { portalSheet_().getRange(o.row, 3, 1, 4).setValues([[o.co, JSON.stringify(o.needs), JSON.stringify(o.goals), new Date()]]); }
function portalGetOrMake_(ph, co) {
  const k = phKey_(ph); if (k.length < 7) throw new Error('رقم العميل ناقص، ما أكدر أسوي إله رابط');
  let o = portalFind_('ph', k); if (o) { if (co && o.co !== co) { o.co = co; portalSave_(o); } return o; }
  const t = Utilities.getUuid().replace(/-/g, '').slice(0, 20);
  const sh = portalSheet_(); sh.appendRow([t, "'" + k, co || '', '[]', '[]', new Date()]);
  return { row: sh.getLastRow(), t: t, ph: k, co: co || '', needs: [], goals: [] };
}

// خدمات العميل من شيت المتابعة (نفس قراءة الواجهة) + مراحلها من ملاحظات الأيام + هل سطره أحمر
const PORTAL_STEPS = [['تعويض', '🎁 تعويض', 'comp'], ['أول يوم ترويج', '🚀 أول يوم ترويج', 'first'], ['تم تسليم الحساب', '✅ تم الاستلام', 'got'], ['تم التجديد', '🔄 تجدد اشتراكك', 'renew'], ['انتهاء اشتراك', 'انتهى الاشتراك', 'end']];
const PORTAL_RED = ['#ff0000'];
function portalServices_(k) {
  const C = CacheService.getScriptCache(), ck = 'psv_' + k; const hit = C.get(ck); if (hit) return JSON.parse(hit); // دقيقتين: التحديث المتكرر ما يضغط على الخادم
  const res = portalServices0_(k); try { C.put(ck, JSON.stringify(res), 120); } catch (e) {} return res;
}
function portalServices0_(k) {
  const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB); if (!sh) return { list: [], staff: [], red: false };
  const last = sh.getLastRow(), rows = sh.getRange(1, 1, last, Math.min(sh.getLastColumn(), 45)).getDisplayValues();
  const bgs = sh.getRange(1, 1, last, 1).getBackgrounds(); const fm = followInfo_().m;
  let hi = rows.findIndex((r, i) => i < 8 && String(r[0]).trim() === 'اسم الشركة'); if (hi < 0) hi = 3;
  let di = rows[hi].findIndex(x => /^\d{1,2}\s*-\s*\d{1,2}$/.test(String(x).trim())); if (di < 0) di = 8;
  const exp = di + 31; let sec = ''; const list = [], staff = []; let n = 0, reds = 0;
  rows.forEach((r, i) => {
    if (i <= hi) return;
    if (!String(r[0]).trim() && !String(r[2]).trim() && String(r[4]).trim()) { sec = String(r[4]).replace('ترويج', '').trim(); return; }
    if (phKey_(r[3]) !== k) return;
    n++; if (PORTAL_RED.indexOf(String(bgs[i][0]).toLowerCase()) >= 0) reds++;
    const steps = [];
    for (let d = 1; d <= 31; d++) { const v = String(r[di - 1 + d] || ''); if (!v.trim()) continue;
      PORTAL_STEPS.forEach(([key, t, kk]) => { if (v.indexOf(key) >= 0) { if (kk === 'comp') { const mm = v.match(/تعويض\s*\d+\s*(يوم|أيام|ايام)?/); if (mm) t = '🎁 ' + mm[0]; } steps.push({ t: t, d: fm + '/' + d, k: kk }); } }); }
    list.push({ co: String(r[0]).trim(), work: String(r[4]).trim(), start: String(r[5]).trim(), end: String(r[exp] || '').trim(), steps: steps });
    const s = String(r[6]).trim() || sec; if (s && staff.indexOf(s) < 0) staff.push(s);
  });
  return { list: list, staff: staff, red: n > 0 && reds === n };
}

// ---- للموظفين (بعد تسجيل الدخول) ----
function portalLink_(p) { const o = portalGetOrMake_(p.ph, String(p.co || '').trim()); return { t: o.t }; }
function portalGet_(p) {
  const o = portalFind_('ph', phKey_(p.ph));
  let red = false; try { red = portalServices_(phKey_(p.ph)).red; } catch (e) {}
  return { t: o ? o.t : '', needs: o ? o.needs : [], goals: o ? o.goals : [], presets: Object.keys(PORTAL_NEEDS), red: red };
}
function portalNeed_(p, who) {
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const o = portalGetOrMake_(p.ph, String(p.co || '').trim());
    if (p.op === 'del') { o.needs = o.needs.filter(x => x.id !== String(p.id)); }
    else {
      const t = String(p.t || '').trim().slice(0, 60), note = String(p.note || '').trim().slice(0, 200);
      if (!t) throw new Error('اكتب النقص');
      if (o.needs.some(x => x.t === t)) throw new Error('هذا النقص مضاف قبل');
      if (o.needs.length >= 15) throw new Error('كافي نواقص لهذا العميل');
      o.needs.push({ id: String(Date.now()), t: t, note: note, by: who.name || 'الإدارة', at: fmt_(new Date(), 'yyyy-MM-dd'), ans: '', ansAt: '' });
    }
    portalSave_(o); return { needs: o.needs, goals: o.goals, t: o.t };
  } finally { lock.releaseLock(); }
}

// ---- للعميل (بدون تسجيل دخول): قبل auth_ ----
function portalPublic_(req) {
  const p = req.params || {}; const t = String(p.t || '').replace(/[^a-f0-9]/gi, '').slice(0, 40); if (!t) throw new Error('الرابط ناقص');
  const cache = CacheService.getScriptCache(), fk = 'pf_' + t;
  const rk = 'pr_' + t + '_' + Math.floor(Date.now() / 60000), rn = Number(cache.get(rk) || 0); // حد: 30 طلب بالدقيقة لكل رابط
  if (rn >= 30) throw new Error('طلبات كثيرة. انتظر دقيقة.'); cache.put(rk, String(rn + 1), 90);
  let staff = null;
  if (req.pin) { try { const w = auth_(req.pin); if (w.role !== 'slip') staff = w; } catch (e) {} }
  const o = portalFind_('t', t); if (!o) throw new Error('الرابط مو صحيح. اطلب رابط جديد من قاف.');
  if (!staff) {
    const fails = Number(cache.get(fk) || 0); if (fails >= 5) throw new Error('محاولات كثيرة. جرب بعد ساعة.');
    if (!String(p.pin4 || '').replace(/\D/g, '')) throw new Error('اكتب آخر 4 أرقام من موبايلك.');
    if (String(p.pin4 || '').replace(/\D/g, '') !== o.ph.slice(-4)) { cache.put(fk, String(fails + 1), 3600); throw new Error('الأرقام غلط. اكتب آخر 4 أرقام من موبايلك.'); }
    cache.remove(fk);
  }
  let SV = portalServices_(o.ph);
  if (SV.red && !staff) throw new Error('الرابط متوقف حالياً. تواصل ويا قاف.');
  const op = String(p.op || 'view');
  if (op !== 'view') {
    const lock = LockService.getScriptLock(); lock.waitLock(15000);
    try {
      const x = portalFind_('t', t);
      if (op === 'ans') {
        const n = x.needs.find(y => y.id === String(p.id)); if (!n) throw new Error('هذا البند انشال');
        const ans = p.ans === 'yes' ? 'yes' : p.ans === 'no' ? 'no' : ''; const was = n.ans; n.ans = ans; n.ansAt = fmt_(new Date(), 'yyyy-MM-dd');
        portalSave_(x); o.needs = x.needs;
        if (ans === 'yes' && was !== 'yes' && !staff) {
          const sv = SV; const txt = '🙋 ' + (x.co || 'عميل') + ' يريد خدمة: ' + n.t + ' (من بوابة العميل)';
          sv.staff.concat(PORTAL_BOSS).filter((v, i, a) => a.indexOf(v) === i).forEach(nm => notify_('name:' + nm, txt, '#clients', 'portal-' + t + '-' + n.id + '-' + n.ansAt + '-' + nm));
        }
      } else if (op === 'goalAdd') {
        const g = String(p.g || '').trim().slice(0, 120), d = String(p.d || '').trim().slice(0, 7);
        if (!g) throw new Error('اكتب الهدف'); if (!/^\d{4}-\d{2}$/.test(d)) throw new Error('اختار الشهر');
        if (x.goals.length >= 12) throw new Error('كافي أهداف');
        x.goals.push({ id: String(Date.now()), g: g, d: d, at: fmt_(new Date(), 'yyyy-MM-dd') }); portalSave_(x); o.goals = x.goals;
      } else if (op === 'goalDel') {
        x.goals = x.goals.filter(y => y.id !== String(p.id)); portalSave_(x); o.goals = x.goals;
      } else throw new Error('طلب غير معروف');
    } finally { lock.releaseLock(); }
  }
  const sv = SV;
  return { co: o.co || (sv.list[0] && sv.list[0].co) || '', red: sv.red, services: sv.list.map(s => ({ work: s.work, start: s.start, end: s.end, steps: s.steps })),
    needs: o.needs.map(n => ({ id: n.id, t: n.t, note: n.note, ans: n.ans })), goals: o.goals, staff: !!staff };
}
