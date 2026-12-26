# برج متابعة تقارير نهاية الشهر — Month-End Reporting Control Tower

![Preview](preview.svg)

> **Description:** Arabic RTL month-end *reporting* control tower (web + Excel): task checklist by owner/due day/status/blocker, branch reporting calendar, journal-entry readiness queue (draft → reviewed → posted status only), trial-balance movement review with flag thresholds, P&L variance explanation tracker, open-items (accruals/prepayments/pending) follow-up, evidence/document checklist, weighted readiness score and an overdue/blocked attention list — fictional SAMPLE data only.
>
> **Topics:** `month-end` `financial-reporting` `trial-balance` `variance-analysis` `checklist` `arabic` `rtl` `excel` `openpyxl` `accounting` `control-tower` `branch-reporting`
>
> **Homepage:** https://ahmedezzat72.github.io/month-end-reporting-control-tower/

عرض صمّمه محاسب بمساعدة الذكاء الاصطناعي (accountant-designed, AI-assisted demo).
كل الأسماء والأرقام **SAMPLE خيالية** للعرض والتعلم — ليست بيانات شركة حقيقية.

## النطاق الصادق — ما هذا وما ليس هذا

هذا **برج متابعة تقارير**: تنسيق ومتابعة ومراجعة لما يجب أن يصل ويُراجَع ويُفسَّر
قبل إرسال حزمة تقارير الشهر. هو **لا يدّعي ملكية إقفال الشهر بالكامل**،
ولا يحتوي محرك ترحيل قيود (حالات القيود للمتابعة فقط)، وليس بديلًا عن
مراجعة محاسب مختص لبيانات حقيقية. يختلف عن أنظمة القيود/الأستاذ/ميزان المراجعة
التوليدية: هنا لا تُنشأ القيود ولا تُرحَّل، بل تُتابَع جاهزيتها وتفسيراتها وأدلتها.

## ماذا يفعل؟

- **قائمة مهام نهاية الشهر:** مهمة، فرع، مسؤول، تصنيف، يوم استحقاق
  (0 = آخر يوم بالشهر، +1 = أول يوم عمل بعده)، حالة
  (لم تبدأ / قيد التنفيذ / مكتملة / محظورة)، وزن في الجاهزية، عائق، ودليل مطلوب.
- **تقويم تقارير الفروع:** تقرير لكل فرع بموعد وحالة ويوم تسليم، ونسبة التسليم في الموعد.
- **قائمة جاهزية القيود:** مرجع، بيان، مدين/دائن، توازن، حالة
  (مسودة → تمت مراجعتها → مُرحّلة) كمؤشر متابعة فقط، مُعدّ ومُراجِع.
  القيد غير المتوازن يظهر في قائمة الانتباه ولا يُفترض ترحيله.
- **مراجعة حركة ميزان المراجعة:** حساب، شهر سابق/حالي، تغير وتغير %،
  تنبيه عند تجاوز حد النسبة وحد الأهمية معًا، و«تفسير مطلوب» عند غياب التفسير.
- **تفسير تباينات الأرباح والخسائر (P&L):** موازنة/فعلي/تباين % لكل بند وفرع،
  مسؤول عن التفسير وحالة التفسير.
- **بنود مفتوحة:** مستحقات ومقدمات ومعلّقات بمبلغ ومسؤول وموعد وعمر بالأيام.
- **أدلة ومستندات:** مستلم / ناقص / قيد المراجعة، مرتبطة بالمهمة صاحبة الدليل.
- **مؤشرات ورسوم وقائمة انتباه:** نسبة جاهزية مرجحة بالأوزان، جاهزية حسب الفرع،
  حالات المهام، وقائمة انتباه واحدة للمتأخر والمحظور وغير المتوازن وبلا تفسير والناقص.
- **أدوات:** بحث وفلاتر (فرع/مسؤول/حالة) تحدّث المؤشرات والرسوم والجداول معًا،
  إضافة/تعديل/حذف لكل قسم، تصدير/استيراد مهام CSV، طباعة/PDF،
  حفظ محلي (localStorage) واستعادة SAMPLE أو مسح كامل. لا تُرسل بيانات لأي خادم.
- **فحوص صفرية حية:** مجموع الحالات − الإجمالي، حالات القيود − إجماليها،
  الوزن الكلي − (مكتمل + غير مكتمل)، حالات الأدلة − إجماليها.

## أرقام SAMPLE (اليوم المرجعي +1، حد تنبيه 15%، حد أهمية 10,000 جنيه)

- جاهزية التقارير: **30.2%** (13 من 43 وزنًا)،
  مهام مكتملة 5 من 18، متأخرة 2، محظورة 2.
- قيود: مُرحّلة 3 / تمت مراجعتها 3 / مسودة 4،
  غير متوازنة 1 (مقصودة في SAMPLE لإظهار التنبيه).
- حركات ميزان مُعلَّمة 4 منها بلا تفسير 3؛
  تباينات P&L كبيرة بلا تفسير 2.
- بنود مفتوحة بقيمة 116,750 جنيه؛ أدلة ناقصة 3 من 10؛
  تقارير فروع في الموعد 44.4%.
- عناصر قائمة الانتباه: 13.

## التشغيل

- **الويب:** افتح `index.html` في أي متصفح حديث (يعمل دون اتصال، بلا مكتبات خارجية)،
  أو العرض المباشر: https://ahmedezzat72.github.io/month-end-reporting-control-tower/
- **Excel:** شغّل `python3 build_workbook.py` لتوليد
  `month-end-reporting-control-tower.xlsx` (7 أوراق عربية RTL:
  شرح واستخدام، الإعدادات والقوائم، مهام وتقويم الفروع، قيود وميزان المراجعة،
  تباينات وبنود وأدلة، لوحة المؤشرات، فحوصات صفرية).
  أصفر = إدخال، أزرق = معادلات، قوائم تحقق، صفوف احتياطية لبداية شهر جديد،
  إعداد طباعة A4. بلا ماكرو وبلا روابط خارجية.
- **CSV:** `sample-data.csv` يحتوي مهام SAMPLE بنفس أعمدة التصدير/الاستيراد في الويب.
- **الاختبارات:** `python3 tests/run_tests.py`

## التجاوب (Responsive)

مصمم ليعمل من 320 إلى 1440 بكسل (هاتف/تابلت/لابتوب/سطح مكتب):
`viewport-fit=cover` ومناطق أمان iOS، أهداف لمس ≥44px، خط إدخال 16px على الشاشات الصغيرة،
جداول عريضة تتمرر داخل حاويتها، وطباعة A4 أفقية منفصلة.

## English summary

An Arabic RTL month-end **reporting** control tower for multi-branch finance
teams: who owes what report by which working day, what is blocked and why,
which journal entries are ready for review (status tracking only — no posting
engine), which trial-balance movements and P&L variances still need written
explanations, which accruals/prepayments/pending items are open, and which
evidence documents are missing — rolled into a weighted readiness score and
one attention list. It does **not** claim ownership of a full month-end close.
Fictional SAMPLE data only; accountant-designed, AI-assisted learning demo.

## المؤلف والروابط

- **Ahmed Ezzat Ahmed** — محاسب تقارير مالية ومطابقة إيرادات، Cairo & Remote
- المعرض (Portfolio): https://ahmedezzat72.github.io/
- GitHub: https://github.com/ahmedezzat72

## الترخيص

للتعلم والعرض الشخصي. البيانات خيالية؛ تحقق دائمًا من أي استخدام حقيقي مع محاسب مختص.
