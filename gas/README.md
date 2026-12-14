# كود الخادم (Google Apps Script)

كل قسم بملفه. **عدّل هنا بس**، بعدين شغّل:

    node tools/build.js

- يجمع الأقسام بـ `apps-script/server.js` (اللي يقراه Loader الحالي).
- يجهز `dist/` للنشر المباشر.

بعد «تحويل البرنامج»: كل دفع لـ main ينشر وحده لـ Google عن طريق GitHub Actions (`.github/workflows/deploy-gas.yml`).
الأسرار المطلوبة بـ GitHub: `CLASPRC_JSON`، `GAS_SCRIPT_ID`، `GAS_DEPLOYMENT_ID`.
الرموز `ADMIN_PIN` و`STAFF_PIN` بخصائص السكربت بـ Apps Script، مو بالكود.

للرجوع للطريقة القديمة: الصق `apps-script/Loader.gs` بالمشروع وانشر.
