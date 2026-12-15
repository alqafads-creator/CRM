// ===== Web Push (VAPID ES256) — بدون أي خدمة خارجية =====
const EC_ = (() => { try {
  const B0 = BigInt(0), B1 = BigInt(1), B2 = BigInt(2), B3 = BigInt(3), B4 = BigInt(4), B8 = BigInt(8), B255 = BigInt(255);
  const P = BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff');
  const N = BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551');
  const GX = BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296');
  const GY = BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5');
  const md = (a, m) => { const r = a % m; return r >= B0 ? r : r + m; };
  const pw = (b, e, m) => { let r = B1; b = md(b, m); while (e > B0) { if (e & B1) r = r * b % m; b = b * b % m; e >>= B1; } return r; };
  const inv = (a, m) => pw(a, m - B2, m);
  // Jacobian
  const dbl = (p) => { const [X, Y, Z] = p; if (Y === B0 || Z === B0) return [B0, B1, B0];
    const YY = Y * Y % P, S = B4 * X * YY % P, ZZ = Z * Z % P, M = B3 * (X - ZZ) * (X + ZZ) % P;
    const X3 = md(M * M - B2 * S, P), Y3 = md(M * (S - X3) - B8 * YY * YY, P), Z3 = B2 * Y * Z % P; return [X3, Y3, Z3]; };
  const add = (p, q) => { if (p[2] === B0) return q; if (q[2] === B0) return p;
    const Z1Z1 = p[2] * p[2] % P, Z2Z2 = q[2] * q[2] % P, U1 = p[0] * Z2Z2 % P, U2 = q[0] * Z1Z1 % P,
      S1 = p[1] * q[2] % P * Z2Z2 % P, S2 = q[1] * p[2] % P * Z1Z1 % P;
    if (U1 === U2) return S1 === S2 ? dbl(p) : [B0, B1, B0];
    const H = md(U2 - U1, P), R = md(S2 - S1, P), HH = H * H % P, HHH = H * HH % P, V = U1 * HH % P;
    const X3 = md(R * R - HHH - B2 * V, P), Y3 = md(R * (V - X3) - S1 * HHH, P), Z3 = p[2] * q[2] % P * H % P; return [X3, Y3, Z3]; };
  const mul = (k) => { let r = [B0, B1, B0], a = [GX, GY, B1]; while (k > B0) { if (k & B1) r = add(r, a); a = dbl(a); k >>= B1; }
    const zi = inv(r[2], P), z2 = zi * zi % P; return [r[0] * z2 % P, r[1] * z2 % P * zi % P]; };
  const b2n = (b) => b.reduce((a, x) => (a << B8) | BigInt(x & 255), B0);
  const n2b = (n, len) => { const o = []; for (let i = 0; i < len; i++) { o.unshift(Number(n & B255)); n >>= B8; } return o; };
  // RFC 6979 (k ثابت من المفتاح والرسالة — بدون عشوائية ضعيفة)
  const kOf = (d, h, hmac) => {
    const x = n2b(d, 32), hm = n2b(md(b2n(h), N), 32); let V = Array(32).fill(1), K = Array(32).fill(0);
    K = hmac(K, V.concat([0], x, hm)); V = hmac(K, V); K = hmac(K, V.concat([1], x, hm)); V = hmac(K, V);
    for (;;) { V = hmac(K, V); const k = b2n(V); if (k > B0 && k < N) return k; K = hmac(K, V.concat([0])); V = hmac(K, V); }
  };
  const sign = (d, h, hmac) => { // h = sha256 bytes
    const e = b2n(h); for (;;) { const k = kOf(d, h, hmac); const R = mul(k); const r = md(R[0], N); if (!r) continue;
      const s = md(inv(k, N) * (e + r * d), N); if (!s) continue; return n2b(r, 32).concat(n2b(s, 32)); }
  };
  const pub = (d) => { const Q = mul(d); return [4].concat(n2b(Q[0], 32), n2b(Q[1], 32)); };
  return { N: N, sign: sign, pub: pub, b2n: b2n, md: md };
  } catch (e) { return null; } // لو المحرك ما يدعم BigInt: الإشعارات تتعطل بس، والبرنامج يشتغل عادي
})();

const PUSH_TAB = 'أجهزة الإشعارات';
const pushSheet_ = () => hidden_(PUSH_TAB, ['dev', 'endpoint', 'الاسم', 'الدور', 'القسم', 'وقت التفعيل', 'آخر سحب', 'الجهاز']);
const b64u_ = (bytes) => Utilities.base64EncodeWebSafe(bytes).replace(/=+$/, '');
const sha_ = (str) => Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
const sb_ = (a) => a.map(x => { x &= 255; return x > 127 ? x - 256 : x; });
const hmac_ = (k, v) => Utilities.computeHmacSignature(Utilities.MacAlgorithm.HMAC_SHA_256, sb_(v), sb_(k));
function vapidD_() {
  const pr = PropertiesService.getScriptProperties(); let d = pr.getProperty('vapid_d');
  if (!d) { // مفتاح خاص يتولد بالخادم نفسه ويبقى بيه
    const seed = sha_(Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid() + Date.now());
    if (!EC_) throw new Error('الخادم ما يدعم إشعارات التلفون'); const n = EC_.md(EC_.b2n(seed), EC_.N - BigInt(1)) + BigInt(1); d = n.toString(16); pr.setProperty('vapid_d', d); pr.deleteProperty('vapid_pub');
  }
  return BigInt('0x' + d);
}
function vapidPub_() { const pr = PropertiesService.getScriptProperties(); let k = pr.getProperty('vapid_pub'); if (!k) { k = b64u_(EC_.pub(vapidD_())); pr.setProperty('vapid_pub', k); } return k; }
function vapidJwt_(aud) {
  const c = CacheService.getScriptCache(), ck = 'qaf_vj_' + aud; const hit = c.get(ck); if (hit) return hit;
  const enc = (o) => b64u_(Utilities.newBlob(JSON.stringify(o)).getBytes());
  const head = enc({ typ: 'JWT', alg: 'ES256' }) + '.' + enc({ aud: aud, exp: Math.floor(Date.now() / 1000) + 12 * 3600, sub: 'https://alqafads-creator.github.io' });
  const jwt = head + '.' + b64u_(EC_.sign(vapidD_(), sha_(head), hmac_)); c.put(ck, jwt, 6 * 3600); return jwt;
}
function pushSub_(p, who, role) {
  const ep = String(p.endpoint || ''); if (!/^https:\/\//.test(ep)) throw new Error('اشتراك غير صحيح');
  const sh = pushSheet_(), n = sh.getLastRow() - 1, v = n > 0 ? sh.getRange(2, 1, n, 2).getDisplayValues() : [];
  const i = v.findIndex(r => r[1] === ep), dev = i >= 0 ? v[i][0] : Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  const row = [dev, ep, who.name || '', role, who.dept || '', new Date(), '', String(p.ua || '').slice(0, 80)];
  if (i >= 0) sh.getRange(i + 2, 1, 1, 8).setValues([row]); else sh.appendRow(row);
  CacheService.getScriptCache().remove('qaf_push'); return dev;
}
function pushOff_(dev) { if (!dev) return; const sh = pushSheet_(), n = sh.getLastRow() - 1; if (n < 1) return; const v = sh.getRange(2, 1, n, 1).getDisplayValues(); for (let i = v.length - 1; i >= 0; i--) if (v[i][0] === dev) sh.deleteRow(i + 2); CacheService.getScriptCache().remove('qaf_push'); }
function pushSubs_() {
  const c = CacheService.getScriptCache(), hit = c.get('qaf_push'); if (hit) return JSON.parse(hit);
  const sh = pushSheet_(), n = sh.getLastRow() - 1; const out = n > 0 ? sh.getRange(2, 1, n, 7).getDisplayValues().filter(r => r[0] && r[1]).map(r => ({ dev: r[0], ep: r[1], name: r[2], role: r[3], dept: r[4] })) : [];
  try { c.put('qaf_push', JSON.stringify(out), 300); } catch (e) {} return out;
}
// يرسل «نبضة» بدون محتوى؛ التلفون يسحب نص الإشعار من الخادم (فما يحتاج تشفير)
function pushSend_(to, only) {
  if (!EC_) return;
  if (!only) { if (!pushSubs_().some(x => notifFor_(to, { name: x.name, dept: x.dept }, x.role))) return;
    const c = CacheService.getScriptCache(), q = JSON.parse(c.get('qaf_pushq') || '[]'); if (q.indexOf(to) < 0) q.push(to); c.put('qaf_pushq', JSON.stringify(q), 3600); PUSH_PEND = true; return; }
  pushSendNow_(to, only);
}
function pushFlush_() {
  const c = CacheService.getScriptCache(), q = JSON.parse(c.get('qaf_pushq') || '[]'); if (!q.length) return 0; c.remove('qaf_pushq');
  q.forEach(to => { try { pushSendNow_(to); } catch (e) {} }); return q.length;
}
function pushSendNow_(to, only) {
  const subs = pushSubs_().filter(x => only ? x.dev === only : notifFor_(to, { name: x.name, dept: x.dept }, x.role)); if (!subs.length) return;
  const reqs = subs.map(x => { const aud = x.ep.match(/^https:\/\/[^\/]+/)[0];
    return { url: x.ep, method: 'post', muteHttpExceptions: true, payload: '', contentType: 'application/octet-stream',
      headers: { TTL: '86400', Urgency: 'high', Authorization: 'vapid t=' + vapidJwt_(aud) + ', k=' + vapidPub_() } }; });
  const res = UrlFetchApp.fetchAll(reqs); const dead = [];
  res.forEach((r, i) => { const c = r.getResponseCode(); if (c === 404 || c === 410) dead.push(subs[i].dev); });
  dead.forEach(pushOff_);
}
function pushTest_(dev) { const s = pushSubs_().find(x => x.dev === dev); if (!s) throw new Error('هذا الجهاز مو مفعّل'); CacheService.getScriptCache().put('qaf_ptest_' + dev, '1', 600); pushSend_('', dev); }
function pushPull_(dev) {
  if (!/^[0-9a-f]{40}$/.test(dev)) return []; const s = pushSubs_().find(x => x.dev === dev); if (!s) return [];
  const c = CacheService.getScriptCache(), lk = 'qaf_plast_' + dev; const last = Number(c.get(lk) || 0) || Date.now() - 15 * 60000;
  const out = [];
  if (c.get('qaf_ptest_' + dev)) { c.remove('qaf_ptest_' + dev); out.push({ id: 'test', text: '✅ إشعارات التلفون شغالة', link: '#home' }); }
  const sh = notifSheet_(), n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(Math.max(2, sh.getLastRow() - 40), 1, Math.min(n, 41), 5).getValues().forEach(r => { const t = r[1] instanceof Date ? r[1].getTime() : 0;
    if (t > last && String(r[3]) && notifFor_(String(r[2]), { name: s.name, dept: s.dept }, s.role)) out.push({ id: String(r[0]), text: String(r[3]), link: String(r[4] || '') }); });
  c.put(lk, String(Date.now()), 21600); return out.slice(-5);
}
function pushLast_(dev) { const s = pushSubs_().find(x => x.dev === dev); if (!s) return null; const sh = notifSheet_(), n = sh.getLastRow() - 1; if (n < 1) return null;
  const v = sh.getRange(Math.max(2, sh.getLastRow() - 40), 1, Math.min(n, 41), 5).getValues().filter(r => String(r[3]) && notifFor_(String(r[2]), { name: s.name, dept: s.dept }, s.role)); const r = v[v.length - 1]; return r ? { id: String(r[0]), text: String(r[3]), link: String(r[4] || '') } : null; }
const kIqd_ = (n) => Math.round(Number(n) || 0).toLocaleString('en-US');
function notifyReceipt_(d, kind) {
  const who = String(d.company || d.client || '').trim(); const staff = String(d.staff || '').trim();
  if (kind === 'جديد' || kind === 'فحص') notify_('all', '👤 تم إضافة عميل جديد: ' + who + (d.work ? ' · ' + d.work : '') + (staff ? ' · ' + staff : ''), '#clients');
  if (kind === 'تسديد') notify_('office', '💰 تسديد مديونية: ' + who + ' · ' + kIqd_(d.paid) + ' د.ع', '#debts');
  else notify_('boss', '🧾 وصل جديد: ' + who + ' · ' + kIqd_(d.paid) + ' د.ع' + (staff ? ' · ' + staff : ''), '#newcl');
}
// إشعارات تنحسب وحدها: موظف ما بصم، واشتراك ينتهي باجر
// ---- الشغل الخلفي: مؤقت Google (tick بالمشغّل) كل ٥ دقايق. إذا المؤقت مو شغال، يرجع يشتغل داخل فحص الإشعارات مثل قبل ----
function bgJobs_() { try { notifAuto_(); } catch (e) {} try { attAutoSync_(); } catch (e) {} try { slipWarm_(); } catch (e) {} try { backupWeekly_(); } catch (e) {} try { slipRoll_(); } catch (e) {} try { rollNotify_(); } catch (e) {} }
const bgOn_ = () => Number(PropertiesService.getScriptProperties().getProperty('bg_at') || 0) > Date.now() - 15 * 60000;
// ---- نسخة احتياطية كل جمعة: خاص جدا (هالسنة + الجاية) + المتابعة + ادارة المهام ← مجلد «نسخ قاف الاحتياطية» بـ Drive. نخلي آخر 8 جمع ----
const BK_DIR = 'نسخ قاف الاحتياطية';
function backupWeekly_(force) {
  const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), pr = PropertiesService.getScriptProperties();
  if (!force && (fmt_(now, 'u') !== '5' || Number(fmt_(now, 'H')) < 3 || pr.getProperty('bk_last') === day)) return 'skip';
  if (typeof DriveApp === 'undefined') return 'no drive';
  const it = DriveApp.getFoldersByName(BK_DIR), dir = it.hasNext() ? it.next() : DriveApp.createFolder(BK_DIR);
  const ids = [[MONEY_ID, 'خاص جدا ' + MONEY_YEAR], [moneyNextId_(), 'خاص جدا ' + (MONEY_YEAR + 1)], [followId_(), 'المتابعة'], [DEBT_ID, 'ادارة المهام']];
  const done = [];
  ids.forEach(([id, n]) => { if (!id || done.some(x => x[0] === id)) return; try { DriveApp.getFileById(id).makeCopy('نسخة ' + day + ' · ' + n, dir); done.push([id, n]); } catch (e) {} });
  pr.setProperty('bk_last', day);
  // نحذف (للسلة) النسخ الأقدم من 8 أسابيع
  const old = fmt_(new Date(now.getTime() - 56 * 864e5), 'yyyy-MM-dd'), fs = dir.getFiles();
  while (fs.hasNext()) { const f = fs.next(), m = f.getName().match(/^نسخة (\d{4}-\d{2}-\d{2})/); if (m && m[1] < old) f.setTrashed(true); }
  return done.map(x => x[1]).join('، ');
}
function bgTick_() {
  PropertiesService.getScriptProperties().setProperty('bg_at', String(Date.now()));
  const t = Date.now(); bgJobs_(); try { pushFlush_(); } catch (e) {} return Date.now() - t;
}
function notifAuto_() {
  const c = CacheService.getScriptCache(); if (c.get('qaf_notif_auto')) return; c.put('qaf_notif_auto', '1', 300);
  const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), m = minOf_(fmt_(now, 'HH:mm')), fri = fmt_(now, 'u') === '5';
  try {
    const live = attLive_();
    if (live && day >= live && !fri && m >= 630 && m <= ATT_RULE.inClose) {
      const data = attData_(day, day);
      attPeople_().forEach(u => {
        const r = attRule_(u); if (m < r.grace + 15) return;
        if (data.punches.some(x => x.day === day && x.name === u.name && x.kind === 'دخول')) return;
        if (data.leaves.some(x => x.name === u.name && fullLv_(x) && day >= x.from && day <= (x.to || x.from))) return;
        notify_('boss', '⏰ ' + u.name + ' ما بصم لحد ' + h12_(r.grace + 15), '#att', 'np:' + day + ':' + u.name);
      });
    }
  } catch (e) {}
  try {
    if (m < 540) return; // بعد 9 الصبح
    const t = new Date(now.getTime() + 864e5); const tm = Number(fmt_(t, 'M')), td = Number(fmt_(t, 'd'));
    const sh = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB); if (!sh) return;
    const v = sh.getRange(1, 1, sh.getLastRow(), cols_(sh)).getDisplayValues();
    v.forEach((r, i) => {
      if (i < lay_(sh).first - 1) return; const e = String(r[cols_(sh) - 1] || '').trim().match(/^(\d+)\s*[\\\/]\s*(\d+)$/);
      if (!e || Number(e[1]) !== tm || Number(e[2]) !== td) return;
      const staff = String(r[6] || '').trim(); if (!staff) return;
      notify_('name:' + staff, '📅 اشتراك ينتهي باجر: ' + (r[0] || r[2]).trim() + (r[4] ? ' · ' + r[4].trim() : ''), '#clients', 'exp:' + day + ':' + (i + 1));
    });
  } catch (e) {}
}
function notifList_(who, role) {
  if (!bgOn_()) bgJobs_(); try { pushFlush_(); } catch (e) {} // إذا مؤقت Google شغال، الشغل الخلفي ما ينتظره الموظف
  const c = CacheService.getScriptCache(); let all = null; const hit = c.get('qaf_notif');
  if (hit) all = JSON.parse(hit);
  else {
    const sh = notifSheet_(); const n = sh.getLastRow() - 1;
    all = n > 0 ? sh.getRange(Math.max(2, sh.getLastRow() - 299), 1, Math.min(n, 300), 6).getValues().filter(r => String(r[0]) && String(r[3])).map(r => ({ id: String(r[0]), t: r[1] instanceof Date ? r[1].getTime() : (Number(String(r[0]).slice(0, 13)) || 0), to: String(r[2]), text: String(r[3]), link: String(r[4]), k: String(r[5]) })) : [];
    try { c.put('qaf_notif', JSON.stringify(all), 60); } catch (e) {}
  }
  const boss = role === 'admin' || role === 'manager', office = boss || role === 'office';
  const mine = all.filter(x => notifFor_(x.to, who, role));
  const day = Date.now() - 864e5;
  return { now: Date.now(), items: mine.filter(x => x.t > day || x.k === 'manual-pin').slice(-40).reverse().map(x => ({ id: x.id, t: x.t, text: x.text, link: x.link, pin: x.k === 'manual-pin', man: x.k.indexOf('manual') === 0 })) };
}

function notifFor_(to, who, role) {
  const boss = role === 'admin' || role === 'manager', office = boss || role === 'office';
  if (to === 'all') return true; if (to === 'boss') return boss; if (to === 'office') return office;
  if (to.indexOf('dept:') === 0) return boss || (who.dept || '') === to.slice(5);
  if (to.indexOf('name:') === 0) return !!who.name && who.name === to.slice(5);
  return false;
}
const SEEN_TAB = 'قراءة الإشعارات';
function notifSeen_(p, who) {
  const name = who.name || ''; if (!name) return; const ids = (p.ids || []).map(String).filter(x => /^\d+$/.test(x)).slice(0, 20); if (!ids.length) return;
  seenAdd_(ids, name, String(p.src || '🔔 جرس البرنامج').slice(0, 60));
}
function notifSend_(p) {
  const text = String(p.text || '').trim(); if (!text) throw new Error('اكتب نص الإشعار'); if (text.length > 400) throw new Error('النص طويل، خليه أقصر');
  const to = String(p.to || 'all'); if (!/^(all|office|dept:.+|name:.+)$/.test(to)) throw new Error('اختار لمن');
  const sh = notifSheet_(); sh.appendRow([String(Date.now()) + String(Math.floor(Math.random() * 90 + 10)), new Date(), to, '📢 ' + text, '', p.pin ? 'manual-pin' : 'manual']);
  CacheService.getScriptCache().remove('qaf_notif'); return notifSent_();
}
function notifRecipients_(to) {
  return userRows_().filter(u => !GROUPS_[u.name] && u.active).filter(u => notifFor_(to, { name: u.name, dept: u.dept || '' }, u.role)).map(u => u.name);
}
// يسجل منو شاف الإشعار ومن وين (أول مرة بس لكل شخص)
function seenAdd_(ids, name, src) {
  const sh = hidden_(SEEN_TAB, ['id', 'الاسم', 'الوقت', 'المكان']); if (!String(sh.getRange(1, 4).getValue())) sh.getRange(1, 4).setValue('المكان');
  const n = sh.getLastRow() - 1;
  const have = n > 0 ? sh.getRange(Math.max(2, sh.getLastRow() - 1500), 1, Math.min(n, 1501), 2).getDisplayValues().map(r => r[0] + '|' + r[1]) : [];
  ids.filter(id => have.indexOf(id + '|' + name) < 0).forEach(id => sh.appendRow(["'" + id, name, new Date(), src]));
}
const devName_ = (ua) => /iPhone|iPad|iPod/.test(ua) ? 'آيفون' : /Android/.test(ua) ? 'أندرويد' : 'حاسبة';
function pushSeen_(dev, id) {
  if (!/^[0-9a-f]{40}$/.test(dev) || !/^\d+$/.test(id)) return; const sh = pushSheet_(), n = sh.getLastRow() - 1; if (n < 1) return;
  const r = sh.getRange(2, 1, n, 8).getDisplayValues().find(x => x[0] === dev); if (!r || !r[2]) return;
  seenAdd_([id], r[2], '📱 إشعار التلفون · ' + devName_(r[7]));
}
function notifSent_() {
  const sh = notifSheet_(); const n = sh.getLastRow() - 1; if (n < 1) return [];
  const rows = sh.getRange(2, 1, n, 6).getValues().filter(r => String(r[5]).indexOf('manual') === 0 && String(r[3]));
  const ss = SpreadsheetApp.openById(MONEY_ID).getSheetByName(SEEN_TAB); const k = ss ? ss.getLastRow() - 1 : 0;
  const seen = k > 0 ? ss.getRange(2, 1, k, 4).getValues() : [];
  return rows.slice(-50).reverse().map(r => { const id = String(r[0]); const rec = notifRecipients_(String(r[2])); const sr = seen.filter(x => String(x[0]).replace(/^'/, '') === id), by = sr.map(x => String(x[1]));
    const det = sr.filter(x => rec.indexOf(String(x[1])) >= 0).map(x => ({ name: String(x[1]), t: x[2] instanceof Date ? x[2].getTime() : 0, src: String(x[3] || '🔔 جرس البرنامج') }));
    return { id: id, t: r[1] instanceof Date ? r[1].getTime() : Number(id.slice(0, 13)), to: String(r[2]), text: String(r[3]).replace(/^📢 /, ''), pin: String(r[5]) === 'manual-pin',
      seen: rec.filter(x => by.indexOf(x) >= 0), notSeen: rec.filter(x => by.indexOf(x) < 0), seenD: det }; });
}
function notifEdit_(p) {
  const sh = notifSheet_(); const n = sh.getLastRow() - 1; if (n < 1) throw new Error('ماكو إشعارات');
  const ids = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])); const i = ids.indexOf(String(p.id)); if (i < 0) throw new Error('الإشعار مو موجود');
  if (p.del) sh.deleteRow(i + 2); else sh.getRange(i + 2, 6).setValue(p.pin ? 'manual-pin' : 'manual');
  CacheService.getScriptCache().remove('qaf_notif'); return notifSent_();
}


// ---- تجديد اشتراك عميل قديم: الأحمر يصير أبيض، وانتهاء اليوم يتبدل لتجديد اشتراك ----
const splitCell_ = (v) => String(v || '').split(/\s*\\\s*/).map(x => x.trim()).filter(Boolean);
// تجديد اشتراك: السطر ينتقل لآخر قسم الموظفة (بملاحظاته وألوانه)
function moveToSecEnd_(fs, row) {
  const L = lay_(fs), v = fs.getRange(1, 1, fs.getLastRow(), 8).getDisplayValues();
  let last = row - 1; // index (0-based) لآخر سطر مكتوب بالقسم
  for (let k = row; k < v.length; k++) { if (isHdr_(v[k])) break; if (v[k].slice(0, 7).some(x => String(x).trim())) last = k; }
  if (last <= row - 1 || row < L.first) return row;
  fs.moveRows(fs.getRange(row, 1, 1, fs.getMaxColumns()), last + 2); SpreadsheetApp.flush();
  return last + 1;
}
function renewRow_(fs, row, today, tag, old, cell, U) {
  const dv = fs.getRange(row, lay_(fs).d0, 1, 31).getDisplayValues()[0];
  U.cells = []; let todayVal = null;
  dv.forEach((v, k) => {
    const day = k + 1, ps = splitCell_(v); if (ps.indexOf(END_TXT) < 0) return;
    if (day === today) todayVal = ps.map(x => x === END_TXT ? tag : x).join(' \\ ');
    else if (day > today) { U.cells.push([dayCol_(fs, day), v]); fs.getRange(row, dayCol_(fs, day)).setValue(ps.filter(x => x !== END_TXT).join(' \\ ')); }
  });
  // تاريخ الانتهاء القديم إذا بعده ما وصل، ينشال (الجديد ينحط مع أول يوم ترويج)
  const ex = String(fs.getRange(row, cols_(fs)).getDisplayValue() || '').trim(); const m = ex.match(/^(\d+)\s*[\\\/]\s*(\d+)$/);
  if (m) { const f = followInfo_(); const em = Number(m[1]), ed = Number(m[2]);
    const later = (em === f.m && ed > today) || (em !== f.m && ((em - f.m + 12) % 12) <= 6 && em !== f.m);
    if (later) { U.exp = ex; U.expCleared = true; fs.getRange(row, cols_(fs)).clearContent(); } }
  cell.setValue(todayVal !== null ? todayVal : (old ? old + ' \\ ' + tag : tag));
  if (todayVal !== null) cell.setBackground('#ffffff').setFontColor(null).setFontWeight(null);
  SpreadsheetApp.flush(); paintRowEnds_(fs, row);
}
// مربعات الانتهاء بعد آخر تجديد تبقى حمرة، واللي قبله تصير بيضة
function paintRowEnds_(fs, row) {
  const dv = fs.getRange(row, lay_(fs).d0, 1, 31).getDisplayValues()[0]; let last = 0;
  dv.forEach((v, k) => { if (splitCell_(v).some(x => x.indexOf('تجديد اشتراك') === 0)) last = k + 1; });
  dv.forEach((v, k) => { const d = k + 1; if (splitCell_(v).indexOf(END_TXT) < 0) return; const c = fs.getRange(row, dayCol_(fs, d));
    if (d > last) c.setBackground(END_BG).setFontColor('#ffffff').setFontWeight('bold'); else c.setBackground('#ffffff').setFontColor(null).setFontWeight(null); });
}

// تنزيل خصومات البصمة وحدها: أول فتح باليوم (يكمل اليوم اللي قبله)، الساعة 1 الظهر (الغياب)، 8 و10 المسا (نسيان الخروج)
// يوم 28: كل موظف ينفتحله تبويب الشهر الجديد بالراتب الاسمي (مرة وحدة لكل شهر)
function slipRoll_() {
  try {
    const fm = slipMonthOf_(fmt_(new Date(), 'yyyy-MM-dd')); const key = 'slip_roll:' + fm.y + '-' + fm.m;
    const pr = PropertiesService.getScriptProperties(); if (pr.getProperty(key)) return;
    const c = CacheService.getScriptCache(); if (c.get('qaf_slip_roll')) return; c.put('qaf_slip_roll', '1', 300);
    let bad = 0; staffList_().forEach(s => { try { if (!slipTab_(SpreadsheetApp.openById(s.id), fm.m)) bad++; } catch (e) { bad++; } });
    if (!bad) pr.setProperty(key, fmt_(new Date(), 'yyyy-MM-dd HH:mm'));
    c.remove('qaf_slip_roll');
  } catch (e) {}
}
function attAutoSync_() {
  try {
    if (!attLive_()) return;
    const c = CacheService.getScriptCache(); if (c.get('qaf_att_auto')) return; c.put('qaf_att_auto', '1', 50);
    const now = new Date(), day = fmt_(now, 'yyyy-MM-dd'), m = minOf_(fmt_(now, 'HH:mm'));
    const phases = [['a', 0], ['b', ATT_RULE.inClose + 1], ['c', ATT_RULE.endEarly + 121], ['d', ATT_RULE.endLate + 121]].filter(x => m >= x[1]);
    const pr = PropertiesService.getScriptProperties(); const done = pr.getProperty('att_auto2') || '';
    const due = phases.filter(x => done.indexOf(day + x[0]) < 0); if (!due.length) return;
    if (c.get('qaf_att_running')) return; c.put('qaf_att_running', '1', 300);
    const res = attSyncAll_();
    if (res.some(x => x.ok)) pr.setProperty('att_auto2', due.map(x => day + x[0]).join(',') + ',' + (done.indexOf(day) >= 0 ? done : ''));
    c.remove('qaf_att_running');
  } catch (e) {}
}

// «تم تسليم الحساب» (قسم البرمجة): السطر كامل يصير أحمر، ولونه الأصلي ينحفظ بملاحظة على خانة الشركة حتى يرجع إذا انحذف
const HAND_BG = '#E53935';
function handRow_(sh, row, on) {
  const a = sh.getRange(row, 1), rg = sh.getRange(row, 1, 1, cols_(sh));
  if (on) {
    const note = String(a.getNote() || ''); if (note.indexOf('qafbg:') < 0) a.setNote('qafbg:' + (a.getBackground() || '#ffffff'));
    rg.setBackground(HAND_BG).setFontColor('#ffffff').setFontWeight('bold');
  } else {
    const m = String(a.getNote() || '').match(/qafbg:(#[0-9a-fA-F]{6})/);
    rg.setBackground(m ? m[1] : '#ffffff').setFontColor(null).setFontWeight(null); a.setNote('');
    try { paintRowEnds_(sh, row); } catch (e) {}
  }
}

