// ================= إلغاء وصل (للمالك والمديرة) =================
function findFollowRow_(fs, co, ph, hint) {
  const v = fs.getRange(1, 1, fs.getLastRow(), 4).getDisplayValues();
  const ok = (k) => v[k] && v[k][0].trim() === String(co).trim() && v[k][3].trim() === String(ph).trim();
  if (hint && ok(hint - 1)) return hint;
  for (let d = 1; d < 60; d++) { if (ok(hint - 1 + d)) return hint + d; if (ok(hint - 1 - d)) return hint - d; }
  const k = v.findIndex((r, i) => ok(i)); return k >= 0 ? k + 1 : 0;
}
function cancelReceipt_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const out = []; const iso = String(p.iso || ''); const no = String(p.no || '');
    let lg = logSheet_(logYearOf_(iso)); // سجل سنة الوصل، وإذا ما لكاه نشوف السجلات الثانية
    let li = -1, r = null, U = null;
    if (no) for (const sh of [lg].concat(logSheetsAll_().filter(x => x.getParent().getId() !== lg.getParent().getId()))) {
      if (!sh || sh.getLastRow() < 2) continue;
      const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues();
      li = rows.findIndex(x => String(x[1]) === no && String(x[2]) === iso && String(x[14]).indexOf('ملغي') < 0);
      if (li >= 0) { lg = sh; r = rows[li]; try { U = JSON.parse(r[16] || '{}'); } catch (e) { U = {}; } break; }
    }
    // 1) خاص جدا
    const m = U && U.money ? U.money : (p.br && p.row ? (() => { const k = Object.keys(BLOCKS).find(x => BLOCKS[x].short === p.br); const parts = iso.split('-').map(Number); let pm = parts[1], py = parts[0]; if (parts[2] >= 28) { pm++; if (pm > 12) { pm = 1; py++; } }
        const id = py === MONEY_YEAR ? MONEY_ID : (py === MONEY_YEAR + 1 ? moneyNextId_() : ''); const t = id && SpreadsheetApp.openById(id).getSheets().find(s => s.getName().replace(/\s/g, '') === 'شهر' + pm);
        return k && t ? { id: id, tab: t.getName(), row: Number(p.row), col: BLOCKS[k].col, name: String(p.name || '') } : null; })() : null);
    if (m) {
      const t = SpreadsheetApp.openById(m.id).getSheetByName(m.tab); const c = t.getRange(m.row, m.col, 1, 3);
      if (String(c.getDisplayValues()[0][0]).trim() === String(m.name).trim()) { c.clearContent(); out.push('خاص جدا ← انمسح سطر ' + m.row); }
      else out.push('خاص جدا ← السطر تغيّر، ما انلمس');
    }
    // 2) المديونية
    const ds = SpreadsheetApp.openById(DEBT_ID).getSheetByName(DEBT_TAB);
    if (U && U.debt) {
      const cur = ds.getRange(U.debt.row, 1, 1, 5).getDisplayValues()[0];
      if (cur[0].trim() === U.debt.co.trim() && cur[2].trim() === U.debt.cl.trim()) { ds.getRange(U.debt.row, 1, 1, 5).clearContent().setBackground(null); out.push('المديونية ← انمسح سطر ' + U.debt.row); }
      else out.push('المديونية ← السطر تغيّر، ما انلمس');
    } else if (no && !U) {
      const v = ds.getRange(1, 1, ds.getLastRow(), 5).getDisplayValues();
      v.forEach((x, k) => { if (String(x[4]).indexOf('وصل ' + no + ' ·') === 0) { ds.getRange(k + 1, 1, 1, 5).clearContent().setBackground(null); out.push('المديونية ← انمسح سطر ' + (k + 1)); } });
    }
    if (U && U.pay) U.pay.filter(x => x.del && x.vals).sort((a, b) => a.row - b.row).forEach(x => { // سطر انحذف لأن انسدد: يرجع بمكانه
      if (x.row > ds.getMaxRows()) ds.insertRowAfter(ds.getMaxRows()); else ds.insertRowBefore(x.row); ds.getRange(x.row, 1, 1, x.vals.length).setValues([x.vals]); if (x.bgs) ds.getRange(x.row, 1, 1, x.bgs.length).setBackgrounds([x.bgs]);
      ds.getRange(x.row, 4).setValue(x.prev); out.push('المديونية ← رجع سطر ' + x.row + ' (' + x.co + ')'); });
    if (U && U.pay) U.pay.filter(x => !x.del).forEach(x => { const cur = ds.getRange(x.row, 1, 1, 4).getDisplayValues()[0];
      if (cur[0].trim() === x.co && cur[2].trim() === x.cl) { ds.getRange(x.row, 4).setValue(x.prev); ds.getRange(x.row, 1, 1, 5).setBackground(x.prevBg); out.push('المديونية ← رجع مبلغ سطر ' + x.row + ' إلى ' + x.prev); } });
    // 3) المتابعة
    if (U && (U.followUpd || U.payFollow || (U.followNew && U.followNew.length))) {
      const fs = SpreadsheetApp.openById(followId_()).getSheetByName(FOLLOW_TAB);
      if (U.followNew && U.followNew.length) {
        const v = fs.getRange(1, 1, fs.getLastRow(), 5).getDisplayValues(); const del = [];
        U.followNew.forEach(n => { const k = v.findIndex((x, i) => del.indexOf(i) < 0 && x[0].trim() === String(n[0]).trim() && x[2].trim() === String(n[2]).trim() && x[3].trim() === String(n[3]).trim() && x[4].trim() === String(n[4]).trim()); if (k >= 0) del.push(k); });
        del.sort((a, b) => b - a).forEach(k => { fs.deleteRow(k + 1); out.push('المتابعة ← انمسح سطر ' + (k + 1)); });
      }
      if (U.followUpd) { const f = U.followUpd; const row = findFollowRow_(fs, f.co, f.ph, f.row);
        if (row) { fs.getRange(row, 2, 1, 6).setValues([f.prev]); fs.getRange(row, f.dayCol).setValue(f.prevDay); fs.getRange(row, 1, 1, cols_(fs)).setBackground(f.prevBg);
          (f.cells || []).forEach(c => fs.getRange(row, c[0]).setValue(c[1])); if (f.exp != null && f.expCleared) fs.getRange(row, cols_(fs)).setValue("'" + f.exp); try { paintRowEnds_(fs, row); } catch (e) {} if (f.moved && f.moved < row) try { fs.moveRows(fs.getRange(row, 1, 1, fs.getMaxColumns()), f.moved); } catch (e) {} out.push('المتابعة ← رجع سطر العميل ' + row + ' مثل ما كان'); }
        else out.push('المتابعة ← ما لكيت سطر العميل، صلحه بيدك'); }
      if (U.payFollow) { const f = U.payFollow; const row = findFollowRow_(fs, f.co, f.ph, f.row); if (row) { fs.getRange(row, 1, 1, cols_(fs)).setBackground(f.prevBg); out.push('المتابعة ← رجع لون سطر العميل'); }
        (f.more || []).forEach(r0 => { const r = findFollowRow_(fs, f.co, f.ph, r0); if (r && r === r0) fs.getRange(r, 1, 1, cols_(fs)).setBackground(COLOR_OWE); }); }
    } else if (!U) out.push('المتابعة ← هذا وصل قديم قبل سجل التراجع، صلح سطر المتابعة بيدك إذا انضاف');
    // 4) السجل
    if (li >= 0) { lg.getRange(li + 2, 15).setValue('ملغي (' + r[14] + ')'); lg.getRange(li + 2, 16).setValue(String(r[15] || '') + ' | ألغاه ' + ((USER_ && USER_.name) || 'الإدارة') + ' ' + Utilities.formatDate(new Date(), 'Asia/Baghdad', 'yyyy-MM-dd HH:mm')); }
    else if (lg) lg.appendRow([new Date(), no || '—', iso, p.br || '', p.name || '', '', '', '', '', 0, 0, 0, 0, '', 'ملغي', 'إلغاء وصل قديم بدون تفاصيل', '']);
    return { done: out };
  } finally { lock.releaseLock(); }
}

