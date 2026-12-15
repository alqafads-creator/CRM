# كود الخادم (Google Apps Script)

كل قسم بملفه. **عدّل هنا بس**، بعدين شغّل:

    node tools/build.js

يجمع الأقسام بـ `apps-script/server.js` ويكتب بصمته بـ `apps-script/version.txt`.

بـ Apps Script اكو ملف واحد: المشغّل (`apps-script/Runner.gs`، مع سطري الرموز بأوله).
يحتفظ بالكود داخل المشروع، ويفحص `version.txt` كل ٥ دقايق؛ إذا تغيّر يسحب `server.js`، يفحصه، ويشغّله. إذا التحديث بيه خطأ يبقى القديم.
زر ▶ `test` بالمحرر: يسحب آخر تحديث هسة ويطبع النسخة.
