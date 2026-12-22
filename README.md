# مرافق الحصة

تطبيق ويب للمعلم لإدارة حصصه وطلابه من الهاتف: الحضور، التقييم السلوكي، الدرجات والتصنيف، والتقارير، مع تصدير Excel.

كل البيانات تُحفظ على جهاز المعلم فقط (IndexedDB)، ولا يوجد خادم ولا حساب.

## التشغيل
npm ci
npm run dev

## النشر
يُبنى المشروع محليًا (`npx vite build --base=./`) ثم تُنسخ النتيجة إلى مجلد `docs`، ويخدمه GitHub Pages من فرع main (Settings ← Pages ← Source: Deploy from a branch ← main /docs).
