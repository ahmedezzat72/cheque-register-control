# سجل الشيكات والشيكات الآجلة — Cheque Register & Post-Dated Cheque Control

![Preview — SAMPLE illustration, not a screenshot](preview.svg)

> **Description:** Arabic RTL real-use cheque-register suite (web + Excel):
> received and issued post-dated cheques through their full lifecycle —
> received, deposited, cleared, bounced with follow-up and replacement link,
> endorsed over, cancelled; issued, presented, cleared — with a weekly
> maturity calendar, attention list, net cheque position, a bank clearing
> forecast (30/60/90 days, daily or weekly, optional user-entered opening
> balance with lowest projected balance and negative warning),
> returned-cheque follow-up aging with next follow-up dates, Excel/CSV
> import with preview, formatted Excel export, JSON backup/restore, print
> reports and live zero-difference checks. Starts empty for real data;
> labelled SAMPLE data is optional.
>
> **Topics:** `cheque-register` `post-dated-cheques` `treasury` `cash-control`
> `arabic` `rtl` `excel` `openpyxl` `accounting` `maturity-calendar` `clearing-forecast` `returned-cheque-aging`
>
> **Live demo:** https://ahmedezzat72.github.io/cheque-register-control/
> **Repository:** https://github.com/ahmedezzat72/cheque-register-control

أداة صممها محاسب بمساعدة الذكاء الاصطناعي (accountant-designed, AI-assisted).
**الإصدار 4 — 29/12/2026:** توقعات حركة البنك من المقاصة لأجل 30 أو 60 أو 90 يوما، يوميا أو أسبوعيا، بتاريخ التحصيل أو الخصم المتوقع للمودع والمقدم وبتاريخ الاستحقاق لغيرهما من القائم، مع رصيد بنكي افتتاحي اختياري يدخله المستخدم وأدنى رصيد متوقع وتاريخه وتنبيه ان صار الرصيد المتوقع سالبا. وأعمار متابعة الشيكات المرتجعة منذ تاريخ الارتجاع في فئات 0-7 و8-30 و31-60 وأكثر من 60 يوما، مع المغطى ببديل وغير المغطى وموعد متابعة قادم اختياري لكل شيك يظهر متأخره في قائمة المتابعة. نسخة JSON صارت إصدار 4 وتحفظ الرصيد الافتتاحي ومواعيد المتابعة، واستعادة نسخة الإصدار 3 تعمل. الإصدار 3 كان الحساب الوسيط للمقاصة بحساب وتاريخ تحصيل أو خصم متوقع، وتخصيصا على فواتير مع غير مخصص، وسلسلة التظهير بنوع وضمان، وسلسلة استبدال بغير مغطى من غير مضاعفة الأصل. الإصدار 2 كان ترقية الاستخدام الحقيقي: يبدأ التطبيق فارغا
لبياناتك الفعلية مع الحفاظ على أي بيانات محفوظة سابقا في المتصفح، وبيانات
SAMPLE اختيارية ومميزة بوضوح. أسماء وبنوك وأرقام SAMPLE **خيالية** — ليست بيانات
شيكات أو بنوك أو شركات حقيقية. بياناتك محلية في متصفحك فقط وغير مضمونة
الحفظ — نزل نسخة JSON احتياطية بانتظام.

## لمن هذا؟

محاسب أو مسؤول خزينة في شركة تتعامل بشيكات آجلة واردة من العملاء وصادرة
للموردين، ويريد في نظرة واحدة: ماذا يستحق هذا الأسبوع، ماذا ارتجع ويحتاج
متابعة، ماذا بقي في الخزنة بلا إيداع، وكم يجب تجهيزه من رصيد للصادر القادم.
هذا السجل عن **مراحل الشيك نفسه**، وهو مختلف عن مطابقة كشف الحساب البنكي
وعن أعمار ذمم العملاء وتحصيلاتهم.

## ماذا يفعل؟

- **شيكات واردة (من العملاء):** رقم الشيك، البنك، الساحب، تاريخا الإصدار
  والاستحقاق، المبلغ بالجنيه، الفاتورة المرتبطة، ومراحل كاملة:
  مستلم ← مودع بالبنك ← محصل، أو مرتجع، أو مظهر للغير (تظهير)، أو ملغي —
  مع تاريخ لكل حالة.
- **شيكات صادرة (للموردين):** نفس الحقول، ودورة: تم إصداره (مصدر) ← مقدم للصرف ← مصروف،
  أو مرتجع، أو ملغي قبل التسليم.
- **مؤشرات لوحة:** وارد قائم، وارد يستحق هذا الأسبوع، متأخر ولم يودع بعد،
  مرتجع (عدد وقيمة، واردا وصادرا)، صادر يستحق خلال 30 يوما، وصافي مركز
  الشيكات (قائم وارد − قائم صادر).
- **قائمة متابعة:** مرتجعة تحتاج متابعة وتسوية، قائمة تجاوزت الاستحقاق أو
  تستحق خلال 7 أيام، وواردة محفوظة بلا إيداع منذ أكثر من 30 يوما.
- **تقويم استحقاق أسبوعي:** القائم واردا وصادرا في فترات (متأخرة، هذا
  الأسبوع، الثاني، الثالث، حتى 30 يوما، بعد 30 يوما) مع رسم أعمدة، ورسم
  ثان للقيم حسب الحالة.
- **مرتجع لا يختفي:** يبقى بقيمته وملاحظة متابعته، مع حقل رابط يصل الشيك
  المرتجع ببديله (والبديل بأصله) في الاتجاهين.
- **فلاتر حية:** نوع / حالة / بنك / بحث / نطاق تاريخ استحقاق / تاريخ تقييم —
  تحدث المؤشرات وقائمة المتابعة والتقويم والجدول معا.
- **إضافة وتعديل وحذف** مع تحقق صارم: المبلغ أكبر من صفر، رقم الشيك فريد
  على نفس البنك، الاستحقاق لا يسبق الإصدار، تاريخ الحالة لا يسبق الإصدار،
  رابط البديل لا يكون نفس الرقم (تحذير إن لم يوجد المرتبط بعد)، وتغيير
  الحالة عند التعديل انتقال صحيح فقط في دورة الحياة. زر «نقل الحالة للخطوة التالية»
  ينقل الشيك خطوة ويختمها بتاريخ التقييم.
- **فحوص التوازن (الفرق لازم صفر) حية:** قائم + محصل + مرتجع + مظهر + ملغي = إجمالي الوارد،
  وقائم + مصروف + مرتجع + ملغي = إجمالي الصادر، ومجموع كل حالة = إجمالي
  سجلها — الفرق المعروض 0.00 دائما عند سلامة البيانات.
- **استيراد Excel/CSV بمعاينة:** عناوين عربية أو إنجليزية، معاينة قبل
  التطبيق وأخطاء مرقمة بالصف (الصفوف الخاطئة تتخطى) وتحذيرات روابط البديل.
- **توقعات المقاصة:** وارد قائم متوقع دخوله وصادر قائم متوقع خروجه يوميا أو أسبوعيا لأجل 30 أو 60 أو 90 يوما من تاريخ التقييم، بصافي كل فترة وصافي تراكمي ورصيد متوقع من رصيد افتتاحي اختياري يدخله المستخدم، وأدنى رصيد متوقع وتاريخه وتنبيه إن أصبح سالبا، وما خارج الأجل مبين وحده. ما فات موعده المتوقع يدخل في يوم التقييم. توقعات مبنية على التواريخ المتوقعة وليست ضمانا من البنك، ولا تشمل أي حركة بنكية أخرى غير شيكات السجل.
- **أعمار المرتجعة وموعد المتابعة:** فئات 0-7 و8-30 و31-60 وأكثر من 60 يوما منذ تاريخ الارتجاع، بعدد وقيمة وغير مغطى لكل فئة، وقائمة الأقدم أولا بحالة البديل وموعد المتابعة القادم. موعد المتابعة حقل اختياري لكل شيك في النموذج وCSV وExcel والنسخة الاحتياطية، والمتأخر منه يظهر في قائمة المتابعة. غير المغطى يحسب من سلسلة الاستبدال من غير مضاعفة الأصل.
- **تصدير ونسخ احتياطي:** Excel منسق (ملخص/شيكات/استحقاقات/مرتجعة/مقاصة وتخصيص/توقعات مقاصة/أعمار المرتجعة/ملخص البنوك والأطراف) بفلاتر وإجماليات، CSV ذهاب وعودة، ونسخة JSON احتياطية إصدار 4 مع استعادة إصدار 3 و4.
- **تقارير طباعة:** قائمة الاستحقاقات، تقرير المرتجعة والمتابعة، كشوف
  البنوك، ملخص الأطراف، وطباعة الصفحة A4.
- **حساب وسيط للمقاصة:** المودع والمقدم يبقيان في وسيط بحساب وتاريخ تحصيل أو خصم متوقع حتى الحسم، مع متأخر الحسم وناقص البيانات، فلا يعدان نقدا في البنك.
- **تخصيص على فواتير:** صيغة فاتورة:مبلغ؛فاتورة:مبلغ، مخصص وغير مخصص، ورفض تجاوز مبلغ الشيك.
- **سلسلة تظهير:** حلقات بالمستلم والنوع (ناقل أو توكيلي أو تأميني) والتاريخ والضمان.
- **سلسلة استبدال:** المرتجع ← بديله ← بديل البديل إن ارتجع، مغطى وغير مغطى من غير مضاعفة الأصل.
- **دليل عربي داخل التطبيق** ومسح كلي بتأكيد مزدوج وكتابة «مسح»، وحفظ
  تلقائي محلي (localStorage) مع بداية فارغة وSAMPLE اختياري.

## أرقام SAMPLE عند تاريخ التقييم 26/12/2026

| المؤشر | القيمة |
|---|---:|
| شيكات واردة قائمة (11 شيكا: مستلم + مودع) | **507,250 ج.م** |
| شيكات صادرة قائمة (6 شيكات: مصدر + مقدم) | **208,250 ج.م** |
| صافي مركز الشيكات | **299,000 ج.م** |
| وارد يستحق هذا الأسبوع (4 شيكات) | 120,050 ج.م |
| وارد متأخر ولم يودع بعد (شيك واحد) | 36,500 ج.م |
| وارد بلا إيداع منذ أكثر من 30 يوما (شيكان) | 121,500 ج.م |
| مرتجعة: 4 شيكات (وارد 98,600 + صادر 14,200) | 112,800 ج.م |
| أعمار المرتجعة: 0-7 / 8-30 / 31-60 / أكثر من 60 يوما | شيك في كل فئة: 14,200 / 47,000 / 18,600 / 33,000 ج.م |
| مرتجعة مغطاة ببديل / غير مغطاة | 47,000 / 65,800 ج.م |
| متابعات مرتجعة متأخرة عن موعدها | شيكان (51,600 ج.م) |
| توقعات 30 يوما برصيد افتتاحي صفر: وارد متوقع / صادر متوقع | 456,050 / 128,950 ج.م |
| توقعات 30 يوما: صافي ورصيد نهاية الأجل / أدنى رصيد متوقع | 327,100 ج.م / 36,500 ج.م بتاريخ 26/12/2026 |
| خارج اجل 30 يوما: وارد / صادر قائم | 51,200 / 79,300 ج.م |
| صادر يستحق خلال 30 يوما (4 شيكات) | 157,150 ج.م |
| وارد محصل / مظهر / ملغي | 210,000 / 19,500 / 24,900 ج.م |
| صادر مصروف / ملغي | 175,000 / 11,900 ج.م |
| إجمالي السجل (19 واردا + 12 صادرا) | 860,250 / 409,350 ج.م |

## التشغيل محليا

**الويب:** افتح `index.html` في أي متصفح — ملف واحد، بلا أي مكتبات خارجية
وبلا اتصال بالإنترنت. غير تاريخ التقييم فتتحدث الاستحقاقات والتنبيهات فورا.

**Excel:** افتح `cheque-register-control.xlsx` — 10 شيتات عربية RTL:

1. **شرح** — ما الملف ولمن وكيف يستخدم، ونطاقه بصدق.
2. **إعدادات** — تاريخ التقييم، حدود التنبيه (بلا إيداع / يستحق قريبا /
   أفق الصادر)، ورصيد بنكي افتتاحي اختياري يدخله المستخدم لتوقعات
   المقاصة (قيمته في SAMPLE صفر)، وقائمة البنوك لقوائم التحقق.
3. **سجل الشيكات الواردة** — إدخال أصفر يشمل موعد المتابعة القادم
   وتاريخ التحصيل أو الخصم المتوقع، و«مبلغ قائم» وأيام الاستحقاق والتنبيه والتاريخ
   البنكي المتوقع وأيام منذ الارتجاع والمغطى ببديل وغير المغطى معادلات
   زرقاء، وقائمة حالة منسدلة.
4. **سجل الشيكات الصادرة** — نفس البنية بحالات الصادر.
5. **الاستحقاقات بالأسبوع** — فترات أسبوعية بـ `SUMIFS`/`COUNTIFS` على عمود
   «مبلغ قائم»، وصافي كل فترة، وفحصا تغطية.
6. **لوحة المتابعة** — 15 مؤشرا كلها معادلات من السجلين، بلا أرقام ثابتة.
7. **مقاصة وتخصيص** — حساب وسيط للمقاصة وتخصيص وسلاسل تظهير واستبدال مع فحصي توازن للحساب الوسيط.
8. **توقعات المقاصة** — حركة بنك متوقعة أسبوعيا لأجل 90 يوما بمعادلات
   حية من التاريخ البنكي المتوقع في السجلين، مع صافي تراكمي ورصيد
   متوقع وأدنى رصيد متوقع وتاريخ نهاية أسبوعه وتنبيه السالب وخارج الأجل.
9. **أعمار المرتجعة** — فئات الأعمار الاربع بمعادلات حية من السجلين
   وتفصيل الأقدم أولا بموعد المتابعة وفحصي تطابق يكون فيهما الفرق صفرا.
10. **فحوصات** — 10 فحوص التوازن (الفرق لازم صفر) يجب أن تبقى 0.00.

الأصفر إدخال، والأزرق معادلات (`SUMIFS` / `COUNTIFS`)، وصفوف احتياطية حتى
الصف 63 مجهزة بمعادلات محروسة، وتحقق من البيانات للحالة والبنك والمبلغ
الموجب، وتجميد صفوف وطباعة A4 مضبوطة لكل شيت، بلا وحدات ماكرو وبلا روابط
خارجية. لإعادة بناء الملف: `python3 build_workbook.py` (يتطلب `openpyxl`).

**CSV:** `sample-data.csv` بنفس صيغة تصدير الويب:
`id,type,cheque_no,bank,party,issue_date,due_date,amount_egp,invoice_ref,status,status_date,follow_up_note,replacement_link,clearing_account,clearing_due,allocation,endorsement_chain,follow_up_date`
— حيث `type` هي `received`/`issued` و`status` هي
`received/deposited/cleared/bounced/endorsed/cancelled` للوارد و
`issued/presented/cleared/bounced/cancelled` للصادر، والاستيراد يقبل نفس
الأعمدة ويتحقق من كل صف قبل الاستبدال.

## النطاق بصدق — ما ليس هذا

- سجل متابعة لبياناتك المحلية، وبيانات SAMPLE التجريبية خيالية بالكامل:
  لا شيكات حقيقية ولا أرصدة بنكية ولا بيانات عملاء أو موردين حقيقيين فيها.
- ليس نظاما محاسبيا متكاملا ولا بديلا عن كشف حساب بنكي أو مراجعة محاسب
  مختص لبيانات حقيقية.
- لا يقدم مشورة مصرفية أو قانونية بشأن الشيكات المرتجعة أو التظهير أو
  المواعيد — لبيانات حقيقية راجع بنكك ومستشارك المختص.
- الحفظ في المتصفح محلي (localStorage) وغير مضمون؛ لا حسابات ولا مزامنة — النسخة الاحتياطية JSON مسؤوليتك.
- توقعات المقاصة مبنية على التواريخ المتوقعة لشيكات السجل فقط وليست
  ضمانا من البنك، والرصيد الافتتاحي رقم يدخله المستخدم بنفسه.

## التوافق

واجهة عربية RTL متجاوبة من 320px حتى الشاشات الكبيرة (320/390/768/820/1024/
1280/1440)، `viewport-fit=cover` مع هوامش أمان (safe-area)، أزرار لمس ≥44px،
خط إدخال 16px على الشاشات الصغيرة بلا منع تكبير، جداول تمرر أفقيا داخل
حاويتها فقط بلا تجاوز لعرض الصفحة، ورسوم مرنة وطباعة A4.

## الاختبارات

```bash
python3 tests/run_tests.py
```

تتحقق من تطابق أرقام الويب وExcel وCSV والمعاينة، ومنطق JavaScript النقي
عبر Node عند توفره، وذهاب وعودة CSV، وشيتات Excel ومعادلاتها وإعادة حسابها
بـ LibreOffice عند توفره (فحوص التوازن (الفرق لازم صفر) = 0)، ومتطلبات التجاوب، وغياب أي
ادعاءات خارج النطاق.

## English summary

An Arabic RTL, single-file web demo plus a 10-sheet Excel workbook for the
**cheque lifecycle register**: post-dated cheques received from customers
(received → deposited → cleared / bounced / endorsed over / cancelled) and
issued to suppliers (issued → presented → cleared / bounced / cancelled),
with cheque number, bank, drawer/payee, issue and maturity dates, linked
invoice reference, status date stamps, bounced-cheque follow-up notes and
replacement-cheque links, clearing suspense with account and expected clearing date, invoice allocation with unallocated remainder, endorsement chains by type and guarantee, replacement chains with uncovered amount, a bank clearing forecast for 30/60/90 days (daily or weekly inflow, outflow, net, running cumulative net and projected balance from an optional user-entered opening balance, with lowest projected balance, its date and a negative-balance warning; a forecast from expected dates, not a bank guarantee), and returned-cheque follow-up aging (0-7, 8-30, 31-60 and over 60 days since return, oldest first, replaced versus still uncovered without double counting, and an optional next follow-up date per cheque with overdue follow-ups flagged). KPIs cover outstanding received/issued, due this
week, overdue-not-deposited, bounced count and value, issued due in the next
30 days and net cheque position, plus a weekly maturity calendar, an
attention list (due soon, bounced, stale undeposited over 30 days), filters
that update KPIs/table/charts together, strictly validated CRUD with legal
status transitions, Excel/CSV import with preview and numbered row errors,
formatted Excel export with forecast and returned-aging sheets, JSON backup v4 with v3 restore, print reports (maturities,
bounced, bank and party statements), an Arabic in-app guide, empty start
with optional labelled SAMPLE, double-confirmation wipe, and live
zero-difference checks. Local browser data only and not guaranteed — keep
JSON backups. Not banking or legal advice. Responsive from 320px to
desktop, no CDN. Live: https://ahmedezzat72.github.io/cheque-register-control/

## المؤلف

أحمد عزت أحمد — محاسب، القاهرة وعن بعد (Cairo & Remote)
· [Portfolio](https://ahmedezzat72.github.io/) · [GitHub](https://github.com/ahmedezzat72)

> Visual polish 27/12/2026: larger status pills, tabular numbers, KPI overflow wrap, visible keyboard focus, 44px touch targets, reduced-motion support.
