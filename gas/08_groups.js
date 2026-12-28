// ================= رموز المجموعات الثلاث (يغيرها المالك من التطبيق) =================
function codes_() {
  CacheService.getScriptCache().remove('qaf_users'); const rows = userRows_();
  const end = (role, fb) => { const r = rows.find(x => GROUPS_[x.name] === role && x.active && x.pin); const p = r ? r.pin : fb; return p ? p.slice(-2) : ''; };
  return [{ which: 'admin', end: end('admin', ADMIN_PIN) }, { which: 'office', end: end('office', STAFF_PIN) }, { which: 'staff', end: end('staff', '') }];
}
function codeSet_(p) {
  const which = String(p.which || ''); const name = Object.keys(GROUPS_).find(k => GROUPS_[k] === which);
  if (!name) throw new Error('رمز غير معروف');
  const pin = String(p.pin || '').trim();
  if (!/^\d{4,8}$/.test(pin)) throw new Error('الرمز لازم يكون أرقام، من 4 لـ 8');
  // ما نقبل رمز مستخدم لمجموعة ثانية
  const rows = userRows_(); const cur = (role, fb) => { const r = rows.find(x => GROUPS_[x.name] === role && x.active && x.pin); return r ? r.pin : fb; };
  const others = { admin: cur('admin', ADMIN_PIN), office: cur('office', STAFF_PIN), staff: cur('staff', '') };
  Object.keys(others).forEach(k => { if (k !== which && others[k] && others[k] === pin) throw new Error('هذا الرمز مستخدم لمجموعة ثانية، اختار غيره'); });
  if (rows.some(x => !GROUPS_[x.name] && x.active && x.pin === pin)) throw new Error('هذا الرمز مستخدم، اختار غيره');
  userSave_({ name: name, role: which, pin: pin, active: true });
  return codes_();
}


// شريط راتب صاحب الرمز (مشاهدة بس) – الاسم من الرمز نفسه، مو من الطلب
function mySlip_(who, p) {
  const name = who && who.name; if (!name) throw new Error('هذا الرمز مشترك وما بيه اسم. اطلب رمز شخصي من الإدارة حتى تشوف شريطك.');
  const s = staffOf_(name, who.dept); if (!s) throw new Error('ما لكيت شريط راتب باسم ' + name + '. كول للإدارة.');
  p = p || {}; const r = slipView_(s, p.year, p.month);
  if (r.none) throw new Error('شريط شهر ' + r.m + ' بعده ما انسوى.');
  return { name: s.n, dept: s.dept, month: r.m, year: r.y, past: r.past, months: slipMonths_(s), base: r.base, add: r.add, ded: r.ded, net: r.net,
    items: r.items.map(x => ({ type: x.type, count: x.count, date: x.date, amount: x.amount, reason: x.reason, ded: x.ded })) };
}

