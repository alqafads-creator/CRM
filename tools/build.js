#!/usr/bin/env node
// يجمع ملفات الخادم (gas/*.js) بملف واحد apps-script/server.js — هذا اللي يقراه Loader الحالي.
// ويجهز مجلد dist/ للنشر المباشر لـ Google Apps Script (clasp).
//   node tools/build.js          ← يبني
//   node tools/build.js --check  ← يتأكد أن server.js مطابق للملفات، وأن الكود يتحمل بدون أخطاء
const fs = require('fs'), path = require('path'), vm = require('vm');
const root = path.join(__dirname, '..'), gas = path.join(root, 'gas');
const parts = fs.readdirSync(gas).filter(f => /^\d\d_.+\.js$/.test(f)).sort();
const native = fs.readdirSync(path.join(gas, 'native')).filter(f => /\.js$/.test(f)).sort();
const read = (f) => fs.readFileSync(f, 'utf8');
const server = parts.map(f => read(path.join(gas, f))).join('\n');
const out = path.join(root, 'apps-script', 'server.js');

// 1) فحص التحميل: كل الملفات بنفس المساحة (مثل Apps Script) بدون ما تلمس أي خدمة
const stub = () => new Proxy(function () {}, { get: (t, k) => k === Symbol.toPrimitive ? () => '' : stub(), apply: () => stub(), construct: () => stub() });
const ctx = vm.createContext({ console, BigInt, Date, Math, JSON, Number, String, Array, Object, RegExp, Error, Promise });
['SpreadsheetApp', 'PropertiesService', 'CacheService', 'LockService', 'UrlFetchApp', 'Utilities', 'DriveApp', 'ContentService', 'HtmlService', 'Session', 'Logger', 'ScriptApp', 'MailApp', 'GmailApp'].forEach(k => { ctx[k] = stub(); });
native.forEach(f => vm.runInContext(read(path.join(gas, 'native', f)), ctx, { filename: 'native/' + f }));
parts.forEach(f => vm.runInContext(read(path.join(gas, f)), ctx, { filename: f }));
['doGet', 'doPost', 'test'].forEach(k => { if (vm.runInContext('typeof ' + k, ctx) !== 'function') throw new Error(k + ' مفقود'); });

if (process.argv.includes('--check')) {
  if (read(out) !== server) { console.error('apps-script/server.js مو مطابق لملفات gas/. شغّل: node tools/build.js'); process.exit(1); }
} else fs.writeFileSync(out, server);

// 2) dist/ للنشر المباشر: الرموز من إعدادات السكربت + كل الأقسام بالترتيب
const dist = path.join(root, 'dist'); fs.rmSync(dist, { recursive: true, force: true }); fs.mkdirSync(dist);
native.forEach(f => fs.copyFileSync(path.join(gas, 'native', f), path.join(dist, f)));
parts.forEach(f => fs.copyFileSync(path.join(gas, f), path.join(dist, f)));
fs.copyFileSync(path.join(gas, 'appsscript.json'), path.join(dist, 'appsscript.json'));
fs.writeFileSync(path.join(dist, 'order.json'), JSON.stringify(native.concat(parts)));
console.log('ok · ' + parts.length + ' أقسام · ' + Math.round(Buffer.byteLength(server) / 1024) + ' كيلوبايت');
