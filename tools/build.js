#!/usr/bin/env node
// يجمع ملفات الخادم (gas/*.js) بملف واحد apps-script/server.js،
// ويكتب version.txt (بصمة الكود) — المشغّل (Runner.gs) بـ Apps Script يفحصها كل ٥ دقايق ويسحب التحديث.
//   node tools/build.js          ← يبني
//   node tools/build.js --check  ← يتأكد أن server.js و version.txt مطابقين، وأن الكود يتحمل بدون أخطاء
const fs = require('fs'), path = require('path'), vm = require('vm'), crypto = require('crypto');
const root = path.join(__dirname, '..'), gas = path.join(root, 'gas');
const parts = fs.readdirSync(gas).filter(f => /^\d\d_.+\.js$/.test(f)).sort();
const read = (f) => fs.readFileSync(f, 'utf8');
const server = parts.map(f => read(path.join(gas, f))).join('\n');
const out = path.join(root, 'apps-script', 'server.js'), vf = path.join(root, 'apps-script', 'version.txt');
const ver = crypto.createHash('sha256').update(server, 'utf8').digest('hex');

// فحص التحميل: نفس طريقة المشغّل (new Function) بدون ما يلمس أي خدمة
const stub = () => new Proxy(function () {}, { get: (t, k) => k === Symbol.toPrimitive ? () => '' : stub(), apply: () => stub(), construct: () => stub() });
const ctx = vm.createContext({ console, BigInt, Date, Math, JSON, Number, String, Array, Object, RegExp, Error, Promise });
['SpreadsheetApp', 'PropertiesService', 'CacheService', 'LockService', 'UrlFetchApp', 'Utilities', 'DriveApp', 'ContentService', 'HtmlService', 'Session', 'Logger', 'ScriptApp'].forEach(k => { ctx[k] = stub(); });
ctx.SRC = server;
const app = vm.runInContext("new Function('ADMIN_PIN', 'STAFF_PIN', SRC + '\\nreturn { doGet: doGet, doPost: doPost };')('a', 'b')", ctx);
if (typeof app.doGet !== 'function' || typeof app.doPost !== 'function') throw new Error('doGet/doPost مفقود');

if (process.argv.includes('--check')) {
  if (read(out) !== server || !fs.existsSync(vf) || read(vf).trim() !== ver) { console.error('apps-script/server.js أو version.txt مو مطابق لملفات gas/. شغّل: node tools/build.js'); process.exit(1); }
} else { fs.writeFileSync(out, server); fs.writeFileSync(vf, ver + '\n'); }
console.log('ok · ' + parts.length + ' أقسام · ' + Math.round(Buffer.byteLength(server) / 1024) + ' كيلوبايت · ' + ver.slice(0, 7));
