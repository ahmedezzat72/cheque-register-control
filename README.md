# سجل الشيكات والشيكات الآجلة — Cheque Register & Post-Dated Cheque Control

![Preview — SAMPLE illustration, not a screenshot](preview.svg)

> **Description:** Arabic RTL real-use cheque-register suite (web + Excel):
> received and issued post-dated cheques through their full lifecycle —
> received, deposited, cleared, bounced with follow-up and replacement link,
> endorsed over, cancelled; issued, presented, cleared — with a weekly
> maturity calendar, attention list, net cheque position, Excel/CSV
> import with preview, formatted Excel export, JSON backup/restore, print
> reports and live zero-difference checks. Starts empty for real data;
> labelled SAMPLE data is optional.
>
> **Topics:** `cheque-register` `post-dated-cheques` `treasury` `cash-control`
> `arabic` `rtl` `excel` `openpyxl` `accounting` `maturity-calendar`
>
> **Live demo:** https://ahmedezzat72.github.io/cheque-register-control/
> **Repository:** https://github.com/ahmedezzat72/cheque-register-control

أداة صمّمها محاسب بمساعدة الذكاء الاصطناعي (accountant-designed, AI-assisted).
**الإصدار 3 — 2026-12-27:** وسيط المقاصة بحساب وتاريخ حسم متوقع، تخصيص على فواتير مع غير مخصص، سلسلة التظهير بنوع وضمان، وسلسلة استبدال بغير مغطى من غير مضاعفة الاصل. الاصدار 2 كان ترقية الاستخدام الحقيقي: يبدأ التطبيق فارغًا
لبياناتك الفعلية مع الحفاظ على أي بيانات محفوظة سابقًا في المتصفح، وبيانات
SAMPLE اختيارية ومُعلَّمة. أسماء وبنوك وأرقام SAMPLE **خيالية** — ليست بيانات
شيكات أو بنوك أو شركات حقيقية. بياناتك محلية في متصفحك فقط وغير مضمونة
الحفظ — نزّل نسخة JSON احتياطية بانتظام.

## لمن هذا؟

محاسب أو مسؤول خزينة في شركة تتعامل بشيكات آجلة واردة من العملاء وصادرة
للموردين، ويريد في نظرة واحدة: ماذا يستحق هذا الأسبوع، ماذا ارتجع ويحتاج
متابعة، ماذا بقي في الخزنة بلا إيداع، وكم يجب تجهيزه من رصيد للصادر القادم.
هذا السجل عن **دورة حياة الشيك نفسه**، وهو مختلف عن مطابقة كشف الحساب البنكي
وعن أعمار ذمم العملاء وتحصيلاتهم.

## ماذا يفعل؟

- **شيكات واردة (من العملاء):** رقم الشيك، البنك، الساحب، تاريخا الإصدار
  والاستحقاق، المبلغ بالجنيه، الفاتورة المرتبطة، ودورة حياة كاملة:
  مستلم ← مودع بالبنك ← محصّل، أو مرتجع، أو مظهّر للغير (تظهير)، أو ملغي —
  مع تاريخ لكل حالة.
- **شيكات صادرة (للموردين):** نفس الحقول، ودورة: مصدر ← مقدّم للصرف ← مصروف،
  أو مرتجع، أو ملغي قبل التسليم.
- **مؤشرات لوحة:** وارد قائم، وارد يستحق هذا الأسبوع، متأخر ولم يُودع بعد،
  مرتجع (عدد وقيمة، واردًا وصادرًا)، صادر يستحق خلال 30 يومًا، وصافي مركز
  الشيكات (قائم وارد − قائم صادر).
- **قائمة انتباه:** مرتجعة تحتاج متابعة وتسوية، قائمة تجاوزت الاستحقاق أو
  تستحق خلال 7 أيام، وواردة محفوظة بلا إيداع منذ أكثر من 30 يومًا.
- **تقويم استحقاق أسبوعي:** القائم واردًا وصادرًا في فترات (متأخرة، هذا
  الأسبوع، الثاني، الثالث، حتى 30 يومًا، بعد 30 يومًا) مع رسم أعمدة، ورسم
  ثانٍ للقيم حسب الحالة.
- **مرتجع لا يختفي:** يبقى بقيمته وملاحظة متابعته، مع حقل رابط يصل الشيك
  المرتجع ببديله (والبديل بأصله) في الاتجاهين.
- **فلاتر حية:** نوع / حالة / بنك / بحث / نطاق تاريخ استحقاق / تاريخ تقييم —
  تحدّث المؤشرات وقائمة الانتباه والتقويم والجدول معًا.
- **إضافة وتعديل وحذف** مع تحقق صارم: المبلغ أكبر من صفر، رقم الشيك فريد
  على نفس البنك، الاستحقاق لا يسبق الإصدار، تاريخ الحالة لا يسبق الإصدار،
  رابط البديل لا يكون نفس الرقم (تحذير إن لم يوجد المرتبط بعد)، وتغيير
  الحالة عند التعديل انتقال صحيح فقط في دورة الحياة. زر «تقديم الحالة»
  ينقل الشيك خطوة ويختمها بتاريخ التقييم.
- **فحوص صفرية حية:** قائم + محصّل + مرتجع + مظهّر + ملغي = إجمالي الوارد،
  وقائم + مصروف + مرتجع + ملغي = إجمالي الصادر، ومجموع كل حالة = إجمالي
  سجلها — الفرق المعروض 0.00 دائمًا عند سلامة البيانات.
- **استيراد Excel/CSV بمعاينة:** عناوين عربية أو إنجليزية، معاينة قبل
  التطبيق وأخطاء مرقمة بالصف (الصفوف الخاطئة تُتخطى) وتحذيرات روابط البديل.
- **تصدير ونسخ احتياطي:** Excel منسق (ملخص/شيكات/استحقاقات/مرتجعة/مقاصة وتخصيص/كشوف بنوك وأطراف)، CSV ذهاب وعودة، ونسخة JSON احتياطية مع استعادة مُتحقق منها.
- **تقارير طباعة:** قائمة الاستحقاقات، تقرير المرتجعة والمتابعة، كشوف
  البنوك، كشوف الأطراف، وطباعة الصفحة A4.
- **وسيط مقاصة:** المودع والمقدم يبقيان في وسيط بحساب وتاريخ حسم متوقع حتى الحسم، مع متاخر الحسم وناقص البيانات، فلا يعدان نقدا في البنك.
- **تخصيص على فواتير:** صيغة فاتورة:مبلغ؛فاتورة:مبلغ، مخصص وغير مخصص، ورفض تجاوز مبلغ الشيك.
- **سلسلة تظهير:** حلقات بالمستلم والنوع (ناقل أو توكيلي أو تأميني) والتاريخ والضمان.
- **سلسلة استبدال:** المرتجع ← بديله ← بديل البديل ان ارتجع، مغطى وغير مغطى من غير مضاعفة الاصل.
- **دليل عربي داخل التطبيق** ومسح كلي بتأكيد مزدوج وكتابة «مسح»، وحفظ
  تلقائي محلي (localStorage) مع بداية فارغة وSAMPLE اختياري.

## أرقام SAMPLE عند تاريخ التقييم 2026-12-26

| المؤشر | القيمة |
|---|---:|
| شيكات واردة قائمة (11 شيكًا: مستلم + مودع) | **507,250 ج.م** |
| شيكات صادرة قائمة (6 شيكات: مصدر + مقدّم) | **208,250 ج.م** |
| صافي مركز الشيكات | **299,000 ج.م** |
| وارد يستحق هذا الأسبوع (4 شيكات) | 120,050 ج.م |
| وارد متأخر ولم يُودع بعد (شيك واحد) | 36,500 ج.م |
| وارد بلا إيداع منذ أكثر من 30 يومًا (شيكان) | 121,500 ج.م |
| مرتجعة: 3 شيكات (وارد 80,000 + صادر 14,200) | 94,200 ج.م |
| صادر يستحق خلال 30 يومًا (4 شيكات) | 157,150 ج.م |
| وارد محصّل / مظهّر / ملغي | 210,000 / 19,500 / 24,900 ج.م |
| صادر مصروف / ملغي | 175,000 / 11,900 ج.م |
| إجمالي السجل (18 واردًا + 12 صادرًا) | 841,650 / 409,350 ج.م |

## التشغيل محليًا

**الويب:** افتح `index.html` في أي متصفح — ملف واحد، بلا أي مكتبات خارجية
وبلا اتصال بالإنترنت. غيّر تاريخ التقييم فتتحدث الاستحقاقات والتنبيهات فورًا.

**Excel:** افتح `cheque-register-control.xlsx` — 8 شيتات عربية RTL:

1. **شرح** — ما الملف ولمن وكيف يُستخدم، ونطاقه بصدق.
2. **إعدادات** — تاريخ التقييم، حدود التنبيه (بلا إيداع / يستحق قريبًا /
   أفق الصادر)، وقائمة البنوك لقوائم التحقق.
3. **سجل الشيكات الواردة** — إدخال أصفر، و«مبلغ قائم» وأيام الاستحقاق
   والتنبيه معادلات زرقاء، وقائمة حالة منسدلة.
4. **سجل الشيكات الصادرة** — نفس البنية بحالات الصادر.
5. **تقويم الاستحقاق** — فترات أسبوعية بـ `SUMIFS`/`COUNTIFS` على عمود
   «مبلغ قائم»، وصافي كل فترة، وفحصا تغطية.
6. **لوحة المتابعة** — 15 مؤشرًا كلها معادلات من السجلين، بلا أرقام ثابتة.
7. **مقاصة وتخصيص** — وسيط مقاصة وتخصيص وسلاسل تظهير واستبدال مع فحصي وسيط صفريين.
8. **فحوصات** — 10 فحوص صفرية يجب أن تبقى 0.00.

الأصفر إدخال، والأزرق معادلات (`SUMIFS` / `COUNTIFS`)، وصفوف احتياطية حتى
الصف 63 مجهزة بمعادلات محروسة، وتحقق من البيانات للحالة والبنك والمبلغ
الموجب، وتجميد صفوف وطباعة A4 مضبوطة لكل شيت، بلا وحدات ماكرو وبلا روابط
خارجية. لإعادة بناء الملف: `python3 build_workbook.py` (يتطلب `openpyxl`).

**CSV:** `sample-data.csv` بنفس صيغة تصدير الويب:
`id,type,cheque_no,bank,party,issue_date,due_date,amount_egp,invoice_ref,status,status_date,follow_up_note,replacement_link,clearing_account,clearing_due,allocation,endorsement_chain`
— حيث `type` هي `received`/`issued` و`status` هي
`received/deposited/cleared/bounced/endorsed/cancelled` للوارد و
`issued/presented/cleared/bounced/cancelled` للصادر، والاستيراد يقبل نفس
الأعمدة ويتحقق من كل صف قبل الاستبدال.

## النطاق بصدق — ما ليس هذا

- سجل متابعة لبياناتك المحلية، وبيانات SAMPLE التجريبية خيالية بالكامل:
  لا شيكات حقيقية ولا أرصدة بنكية ولا بيانات عملاء أو موردين حقيقيين فيها.
- ليس نظامًا محاسبيًا متكاملًا ولا بديلًا عن كشف حساب بنكي أو مراجعة محاسب
  مختص لبيانات حقيقية.
- لا يقدم مشورة مصرفية أو قانونية بشأن الشيكات المرتجعة أو التظهير أو
  المواعيد — لبيانات حقيقية راجع بنكك ومستشارك المختص.
- الحفظ في المتصفح محلي (localStorage) وغير مضمون؛ لا حسابات ولا مزامنة — النسخة الاحتياطية JSON مسؤوليتك.

## التوافق

واجهة عربية RTL متجاوبة من 320px حتى الشاشات الكبيرة (320/390/768/820/1024/
1280/1440)، `viewport-fit=cover` مع هوامش أمان (safe-area)، أزرار لمس ≥44px،
خط إدخال 16px على الشاشات الصغيرة بلا منع تكبير، جداول تُمرَّر أفقيًا داخل
حاويتها فقط بلا تجاوز لعرض الصفحة، ورسوم مرنة وطباعة A4.

## الاختبارات

```bash
python3 tests/run_tests.py
```

تتحقق من تطابق أرقام الويب وExcel وCSV والمعاينة، ومنطق JavaScript النقي
عبر Node عند توفره، وذهاب وعودة CSV، وشيتات Excel ومعادلاتها وإعادة حسابها
بـ LibreOffice عند توفره (فحوص صفرية = 0)، ومتطلبات التجاوب، وغياب أي
ادعاءات خارج النطاق.

## English summary

An Arabic RTL, single-file web demo plus an 8-sheet Excel workbook for the
**cheque lifecycle register**: post-dated cheques received from customers
(received → deposited → cleared / bounced / endorsed over / cancelled) and
issued to suppliers (issued → presented → cleared / bounced / cancelled),
with cheque number, bank, drawer/payee, issue and maturity dates, linked
invoice reference, status date stamps, bounced-cheque follow-up notes and
replacement-cheque links, clearing suspense with account and expected clearing date, invoice allocation with unallocated remainder, endorsement chains by type and guarantee, and replacement chains with uncovered amount. KPIs cover outstanding received/issued, due this
week, overdue-not-deposited, bounced count and value, issued due in the next
30 days and net cheque position, plus a weekly maturity calendar, an
attention list (due soon, bounced, stale undeposited over 30 days), filters
that update KPIs/table/charts together, strictly validated CRUD with legal
status transitions, Excel/CSV import with preview and numbered row errors,
formatted Excel export, JSON backup/restore, print reports (maturities,
bounced, bank and party statements), an Arabic in-app guide, empty start
with optional labelled SAMPLE, double-confirmation wipe, and live
zero-difference checks. Local browser data only and not guaranteed — keep
JSON backups. Not banking or legal advice. Responsive from 320px to
desktop, no CDN. Live: https://ahmedezzat72.github.io/cheque-register-control/

## المؤلف

أحمد عزت أحمد — محاسب، القاهرة وعن بُعد (Cairo & Remote)
· [Portfolio](https://ahmedezzat72.github.io/) · [GitHub](https://github.com/ahmedezzat72)

> Visual polish 2026-12-27: larger status pills, tabular numbers, KPI overflow wrap, visible keyboard focus, 44px touch targets, reduced-motion support.
