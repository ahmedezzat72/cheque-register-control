#!/usr/bin/env python3
"""Build cheque-register-control.xlsx — Arabic RTL, SAMPLE data only.

Cheque lifecycle register (distinct from bank-statement matching and from
customer-collections aging): received cheques (received -> deposited ->
cleared / bounced / endorsed / cancelled) and issued cheques (issued ->
presented -> cleared / bounced / cancelled), maturity calendar, bounced
follow-up with replacement link, and zero-difference checks. v3: clearing suspense, invoice allocation, endorsement chain, replacement chain. v4: bank clearing forecast (weekly, 90 days,
opening balance input), returned-cheque follow-up aging with next
follow-up date, custody/handover log, deposit batches per bank/date,
party risk and duplicate-number warning. v5: cheque-book/leaf inventory
per bank (range, used, void, remaining, next leaf, unexplained gaps),
void register with reason and approver different from preparer, bank
statement line matching for cleared cheques, stop-payment log, cheque
image reference note. Home sheet first with links,
back-to-home on every other sheet, guide last.

Yellow cells = inputs. Blue cells = formulas (SUMIFS / COUNTIFS).
Spare rows carry guarded formulas so new cheques just work.
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(__file__).with_name("cheque-register-control.xlsx")
AS_OF = date(2026, 12, 26)

# ---------------------------------------------------------------- SAMPLE seed
# Fictional SAMPLE data only — no real cheque, bank, customer or supplier data.
# (id, cheque_no, bank, party, issue, due, amount, invoice, status_ar,
#  status_date, follow_up_note, replacement_link)
RECEIVED = [
    ("R-01", "884120", "بنك الواحة", "شركة الأفق للتجارة", date(2026,11,2), date(2027,1,15), 85000, "INV-S-301", "مستلم", date(2026,11,2), "شيك آجل محفوظ بالخزنة — SAMPLE", ""),
    ("R-02", "884135", "بنك الواحة", "شركة الأفق للتجارة", date(2026,12,1), date(2026,12,30), 42000, "INV-S-318", "مستلم", date(2026,12,1), "يودع قبل الاستحقاق بيوم عمل", ""),
    ("R-03", "771902", "بنك الشروق", "مؤسسة الربيع للأغذية", date(2026,11,20), date(2026,12,20), 36500, "INV-S-322", "مستلم", date(2026,11,20), "تجاوز الاستحقاق ولم يودع بعد — اتصال بالعميل", ""),
    ("R-04", "771915", "بنك الشروق", "مؤسسة الربيع للأغذية", date(2026,12,10), date(2026,12,24), 28000, "INV-S-331", "مودع بالبنك", date(2026,12,24), "أودع للتحصيل وفي انتظار الإضافة", ""),
    ("R-05", "552310", "بنك الوادي", "متاجر المدينة الحديثة", date(2026,10,15), date(2026,11,15), 54000, "INV-S-270", "محصل", date(2026,11,16), "تم التحصيل والإضافة", ""),
    ("R-06", "552388", "بنك الوادي", "متاجر المدينة الحديثة", date(2026,12,5), date(2027,1,5), 61500, "INV-S-340", "مستلم", date(2026,12,5), "", ""),
    ("R-07", "330741", "بنك الرمال", "مجموعة التلال للتوزيع", date(2026,11,1), date(2026,12,1), 47000, "INV-S-285", "مرتجع", date(2026,12,2), "مرتجع — تم الاتفاق على شيك بديل", "330755"),
    ("R-08", "330755", "بنك الرمال", "مجموعة التلال للتوزيع", date(2026,12,3), date(2027,1,3), 47000, "INV-S-285", "مستلم", date(2026,12,3), "بديل عن الشيك المرتجع 330741", "330741"),
    ("R-09", "910204", "بنك الواحة", "شركة الساحل للضيافة", date(2026,9,20), date(2026,10,20), 96000, "INV-S-240", "محصل", date(2026,10,21), "تم التحصيل والإضافة", ""),
    ("R-10", "910260", "بنك الواحة", "شركة الساحل للضيافة", date(2026,12,15), date(2027,1,20), 78000, "INV-S-352", "مستلم", date(2026,12,15), "", ""),
    ("R-11", "664018", "بنك الشروق", "مكتبات المعرفة", date(2026,11,10), date(2026,12,10), 19500, "INV-S-298", "مظهر للغير", date(2026,11,25), "تم التظهير لمورد — SAMPLE", ""),
    ("R-12", "664030", "بنك الشروق", "مكتبات المعرفة", date(2026,12,18), date(2026,12,28), 22750, "INV-S-358", "مستلم", date(2026,12,18), "يستحق هذا الأسبوع", ""),
    ("R-13", "221540", "بنك الوادي", "شركة البرج للإلكترونيات", date(2026,9,1), date(2026,10,1), 33000, "INV-S-255", "مرتجع", date(2026,10,3), "مرتجع — في انتظار شيك بديل أو تحويل", ""),
    ("R-14", "221601", "بنك الوادي", "شركة البرج للإلكترونيات", date(2026,12,20), date(2027,2,1), 51200, "INV-S-366", "مستلم", date(2026,12,20), "", ""),
    ("R-15", "448812", "بنك الرمال", "مطاعم الحديقة", date(2026,11,28), date(2026,12,26), 16400, "INV-S-333", "مودع بالبنك", date(2026,12,26), "أودع اليوم — SAMPLE", ""),
    ("R-16", "448830", "بنك الرمال", "مطاعم الحديقة", date(2026,12,12), date(2027,1,12), 24900, "INV-S-345", "ملغي", date(2026,12,19), "ألغي واستبدل بتحويل بنكي", ""),
    ("R-17", "119377", "بنك الواحة", "شركة الأفق للتجارة", date(2026,8,15), date(2026,9,15), 60000, "INV-S-210", "محصل", date(2026,9,16), "تم التحصيل والإضافة", ""),
    ("R-18", "119402", "بنك الواحة", "شركة النور للتوريدات", date(2026,12,22), date(2026,12,31), 38900, "INV-S-370", "مستلم", date(2026,12,22), "يستحق هذا الأسبوع", ""),
    ("R-19", "771940", "بنك الشروق", "مؤسسة الربيع للأغذية", date(2026,10,20), date(2026,11,20), 18600, "INV-S-276", "مرتجع", date(2026,11,22), "مرتجع — وعد بسداد جزئي ومتابعة أسبوعية — SAMPLE", ""),
]
ISSUED = [
    ("I-01", "500101", "بنك الواحة", "مورد التغليف الحديث", date(2026,12,1), date(2027,1,2), 44000, "PUR-S-410", "مصدر", date(2026,12,1), "تأكد من الرصيد قبل الاستحقاق", ""),
    ("I-02", "500102", "بنك الواحة", "شركة الألبان المتحدة", date(2026,11,15), date(2026,12,15), 31500, "PUR-S-388", "مصروف", date(2026,12,16), "تم الصرف", ""),
    ("I-03", "500103", "بنك الواحة", "مؤسسة الخضار الطازج", date(2026,12,10), date(2026,12,29), 18750, "PUR-S-419", "مصدر", date(2026,12,10), "يستحق هذا الأسبوع", ""),
    ("I-04", "500104", "بنك الواحة", "شركة الصيانة المتكاملة", date(2026,10,20), date(2026,11,20), 26000, "PUR-S-360", "مصروف", date(2026,11,21), "تم الصرف", ""),
    ("I-05", "500105", "بنك الواحة", "مورد التغليف الحديث", date(2026,12,18), date(2027,1,25), 58000, "PUR-S-430", "مصدر", date(2026,12,18), "ضمن أفق 30 يوما", ""),
    ("I-06", "500106", "بنك الواحة", "شركة النظافة الشاملة", date(2026,11,1), date(2026,12,1), 14200, "PUR-S-341", "مرتجع", date(2026,12,21), "مرتجع — تسوية فورية مع المورد ومراجعة الرصيد", ""),
    ("I-07", "500107", "بنك الواحة", "مؤسسة الأثاث المكتبي", date(2026,9,10), date(2026,10,10), 72000, "PUR-S-310", "مصروف", date(2026,10,11), "تم الصرف", ""),
    ("I-08", "500108", "بنك الواحة", "شركة الاتصالات التجارية", date(2026,12,22), date(2027,2,10), 21300, "PUR-S-438", "مصدر", date(2026,12,22), "", ""),
    ("I-09", "500109", "بنك الواحة", "مورد التغليف الحديث", date(2026,11,25), date(2026,12,24), 29800, "PUR-S-402", "مقدم للصرف", date(2026,12,24), "قدم للصرف وفي انتظار الخصم", ""),
    ("I-10", "500110", "بنك الواحة", "شركة الألبان المتحدة", date(2026,12,5), date(2027,1,5), 36400, "PUR-S-415", "مصدر", date(2026,12,5), "", ""),
    ("I-11", "500111", "بنك الواحة", "مؤسسة الخضار الطازج", date(2026,11,5), date(2026,12,5), 11900, "PUR-S-375", "ملغي", date(2026,11,6), "ألغي قبل التسليم للمورد", ""),
    ("I-12", "500112", "بنك الواحة", "شركة الصيانة المتكاملة", date(2026,8,20), date(2026,9,20), 45500, "PUR-S-290", "مصروف", date(2026,9,21), "تم الصرف", ""),
]

# v4 SAMPLE extras by cheque id: next follow-up date / expected clearing date
FOLLOW_UP = {"R-07": date(2026,12,28), "R-13": date(2026,12,10),
             "R-19": date(2026,12,20), "I-06": date(2026,12,29)}
# v4 custody / handover / deposit-batch SAMPLE extras by cheque id (additive)
CUSTODY = {cid: "خزنة الفرع الرئيسي — SAMPLE" for cid in
           ["R-01", "R-02", "R-06", "R-08", "R-10", "R-12", "R-14", "R-18"]}
CUSTODY.update({"R-04": "بنك الشروق — SAMPLE", "R-15": "بنك الرمال — SAMPLE"})
HANDOVER = {
    "R-01": "02/11/2026|العميل|خزنة الفرع الرئيسي|استلام مع الفاتورة",
    "R-04": "24/12/2026|خزنة الفرع الرئيسي|مندوب البنك|مع قسيمة ايداع",
    "R-15": "26/12/2026|خزنة الفرع الرئيسي|مندوب البنك|مع قسيمة ايداع"}
DEPOSIT_BATCH = {"R-04": ("DEP-S-01", date(2026,12,24)),
                 "R-15": ("DEP-S-02", date(2026,12,26))}
CLEARING_DUE = {"R-04": date(2026,12,28), "R-15": date(2026,12,29),
                "I-09": date(2026,12,28)}
# v5 SAMPLE extras by cheque id (additive, totals unchanged)
PREPARED_BY = {"R-16": "محاسب الخزنة — SAMPLE", "I-01": "محاسب الموردين — SAMPLE",
               "I-11": "محاسب الموردين — SAMPLE"}
VOID_INFO = {
    "R-16": ("الغي باتفاق مع العميل واستبدل بتحويل بنكي — SAMPLE", "مدير الحسابات — SAMPLE"),
    "I-11": ("خطا قبل التسليم للمورد، الورقة ملغاة ومحفوظة — SAMPLE", "مدير الحسابات — SAMPLE")}
STATEMENT = {"R-05": (date(2026,11,16), 54000), "R-09": (date(2026,10,21), 95950),
             "R-17": (date(2026,9,16), 60000), "I-02": (date(2026,12,16), 31500),
             "I-04": (date(2026,11,21), 26000), "I-07": (date(2026,10,11), 72000)}
STOP_INFO = {"I-08": (date(2026,12,23), date(2027,1,22),
                      "تعليمة ايقاف صرف مسجلة لدى البنك بعد فقدان الشيك — SAMPLE",
                      "STOP-S-01")}
IMAGE_REF = {"R-01": "IMG-S-001 وجه وظهر — SAMPLE"}
# v5 cheque books SAMPLE: (code, bank, first leaf, last leaf, received, custodian)
CHEQUE_BOOKS = [("BK-S-01", "بنك الواحة", 500101, 500125, date(2026,8,1),
                 "خزنة الفرع الرئيسي — SAMPLE")]

RECV_STATUSES = ["مستلم", "مودع بالبنك", "محصل", "مرتجع", "مظهر للغير", "ملغي"]
ISS_STATUSES = ["مصدر", "مقدم للصرف", "مصروف", "مرتجع", "ملغي"]
BANKS = ["بنك الواحة", "بنك الشروق", "بنك الوادي", "بنك الرمال"]

# ------------------------------------------------------------------- styling
TEAL = "0D3B3E"
TEAL2 = "14555A"
GOLD = "B98A2F"
SAND_LIGHT = "F4ECD9"
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # inputs
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formulas
HEAD_FILL = PatternFill("solid", fgColor=TEAL)
TITLE_FILL = PatternFill("solid", fgColor=TEAL)
ACCENT_FILL = PatternFill("solid", fgColor=GOLD)
LIGHT_FILL = PatternFill("solid", fgColor=SAND_LIGHT)
WHITE_BOLD = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Calibri", bold=True, color="FFFFFF", size=16)
SUB_FONT = Font(name="Calibri", color="FFFFFF", size=10)
BOLD = Font(name="Calibri", bold=True, size=11)
NORMAL = Font(name="Calibri", size=11)
SMALL = Font(name="Calibri", size=9, color="555555")
THIN = Side(style="thin", color="D8CBA8")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
MONEY = '#,##0'
MONEY2 = '#,##0.00'
DATEFMT = 'dd/mm/yyyy'

HOME = "الرئيسية"
GUIDE = "شرح"
SETTINGS = "إعدادات"
RECV = "سجل الشيكات الواردة"
ISS = "سجل الشيكات الصادرة"
CAL = "الاستحقاقات بالأسبوع"
DASH = "لوحة المتابعة"
V3 = "مقاصة وتخصيص"
FORECAST = "توقعات المقاصة"
AGING = "أعمار المرتجعة"
CUSTODY_SHEET = "حيازة ودفعات وخطر"
BOOKS_SHEET = "دفاتر وملغي وكشف وايقاف"
CHECKS = "فحوصات"

FIRST, LAST = 4, 63          # register data rows (seed + spare rows)
ASOF_REF = f"'{SETTINGS}'!$B$4"
STALE_REF = f"'{SETTINGS}'!$B$5"
SOON_REF = f"'{SETTINGS}'!$B$6"
HORIZON_REF = f"'{SETTINGS}'!$B$7"
OPENING_REF = f"'{SETTINGS}'!$B$8"


def setup_sheet(ws, title, widths, landscape=True, tab=TEAL2):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.tabColor = tab
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.oddHeader.center.text = f"{title} — SAMPLE"
    ws.oddFooter.center.text = "صفحة &P من &N"
    ws.print_title_rows = "1:3"


def title_block(ws, title, subtitle, last_col, home=False):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    c = ws.cell(row=1, column=1, value=title)
    c.font, c.fill, c.alignment = TITLE_FONT, TITLE_FILL, RIGHT
    ws.row_dimensions[1].height = 30
    if last_col > 1:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col - 1)
    c = ws.cell(row=2, column=1, value=subtitle)
    c.font, c.fill, c.alignment = SUB_FONT, PatternFill("solid", fgColor=GOLD), RIGHT
    ws.row_dimensions[2].height = 20
    if not home and last_col > 1:
        link = ws.cell(row=2, column=last_col, value="رجوع للرئيسية")
        link.hyperlink = Hyperlink(ref=link.coordinate,
                                   location=f"'{HOME}'!A1",
                                   display="رجوع للرئيسية")
        link.font = Font(name="Calibri", bold=True, color="FFFFFF", size=11,
                         underline="single")
        link.fill = PatternFill("solid", fgColor=TEAL2)
        link.alignment = CENTER


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = WHITE_BOLD, HEAD_FILL, CENTER, BORDER
    ws.row_dimensions[row].height = 36
    ws.freeze_panes = ws.cell(row=row + 1, column=1).coordinate
    ws.auto_filter.ref = f"A{row}:{get_column_letter(len(headers))}{row}"


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.font, c.alignment, c.border = font, align, BORDER
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def add_list_validation(ws, formula, rng):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showErrorMessage=True)
    dv.error = "اختر قيمة من القائمة"
    dv.prompt = "اختر من القائمة"
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def build_register(wb, title, seed, statuses, outstanding, party_label, tab):
    ws = wb.create_sheet(title)
    setup_sheet(ws, title, [9, 13, 15, 27, 13, 13, 15, 14, 14, 13, 34, 14, 15, 13, 30,
                            14, 14, 15, 13, 14, 14, 24, 34, 16, 14,
                            22, 30, 22, 15, 15, 14, 15, 15, 30, 16, 26, 13], tab=tab)
    title_block(ws, title,
                "بيانات SAMPLE خيالية • أصفر = إدخال • أزرق = معادلة • حدث الحالة وتاريخها مع كل خطوة في مراحل الشيك", 37)
    header_row(ws, 3, ["المعرف", "رقم الشيك", "البنك", party_label, "تاريخ الإصدار",
                       "تاريخ الاستحقاق", "المبلغ (ج.م)", "الفاتورة المرتبطة", "الحالة",
                       "تاريخ الحالة", "ملاحظة متابعة", "رابط بديل/أصل",
                       "مبلغ قائم", "أيام حتى الاستحقاق", "تنبيه",
                       "موعد المتابعة القادم", "تاريخ التحصيل أو الخصم المتوقع",
                       "التاريخ البنكي المتوقع", "أيام منذ الارتجاع",
                       "مغطى ببديل", "غير مغطى", "مكان الحفظ / الحيازة الحالية",
                       "سجل التسليم (التاريخ|من|الى|ملاحظة؛تسليم اخر)",
                       "رقم دفعة الايداع (وارد فقط)", "تاريخ الايداع في البنك",
                       "معد الشيك (من اصدره او سجله)", "سبب الالغاء (للملغي)",
                       "معتمد الالغاء (مختلف عن المعد)",
                       "تاريخ سطر كشف البنك (للمحصل والمصروف)",
                       "مبلغ سطر كشف البنك (ج.م)", "فرق كشف البنك",
                       "تاريخ تعليمة ايقاف الصرف", "ايقاف الصرف ساري حتى",
                       "سبب ايقاف الصرف", "مرجع البنك لايقاف الصرف",
                       "مرجع صورة الشيك (نص فقط، بلا رفع)", "رقم الورقة (رقمي)"])
    out_cond = ",".join(f'$I{{r}}="{s}"' for s in outstanding)
    for r in range(FIRST, LAST + 1):
        row = seed[r - FIRST] if r - FIRST < len(seed) else None
        vals = list(row) if row else [None] * 12
        for col in range(1, 13):
            fmt = DATEFMT if col in (5, 6, 10) else (MONEY if col == 7 else None)
            align = CENTER if col in (1, 2, 3, 5, 6, 8, 9, 10, 12) else RIGHT
            put(ws, r, col, vals[col - 1] if vals[col - 1] != "" else None,
                YELLOW, fmt, NORMAL, align)
        cond = out_cond.format(r=r)
        put(ws, r, 13, f'=IF($A{r}="","",IF(OR({cond}),$G{r},0))', BLUE, MONEY)
        put(ws, r, 14, f'=IF($A{r}="","",$F{r}-{ASOF_REF})', BLUE, MONEY, NORMAL, CENTER)
        if title == RECV:
            alert = (f'=IF($A{r}="","",IF(AND($P{r}<>"",$P{r}<{ASOF_REF},OR($I{r}="مرتجع",OR({cond}))),"⚠ متابعة متأخرة عن موعدها",'
                     f'IF($I{r}="مرتجع","⚠ مرتجع — متابعة وبديل",'
                     f'IF(AND(OR({cond}),$F{r}<{ASOF_REF}),"⚠ تجاوز الاستحقاق",'
                     f'IF(AND($I{r}="مستلم",{ASOF_REF}-$E{r}>{STALE_REF}),"⚠ بلا إيداع منذ أكثر من "&{STALE_REF}&" يوما",'
                     f'IF(AND(OR({cond}),$F{r}<={ASOF_REF}+{SOON_REF}),"يستحق قريبا","✓"))))))')
        else:
            alert = (f'=IF($A{r}="","",IF(AND($P{r}<>"",$P{r}<{ASOF_REF},OR($I{r}="مرتجع",OR({cond}))),"⚠ متابعة متأخرة عن موعدها",'
                     f'IF($I{r}="مرتجع","⚠ مرتجع — تسوية فورية",'
                     f'IF(AND(OR({cond}),$F{r}<{ASOF_REF}),"⚠ تجاوز الاستحقاق",'
                     f'IF(AND(OR({cond}),$F{r}<={ASOF_REF}+{SOON_REF}),"يستحق قريبا — جهز الرصيد","✓")))))')
        put(ws, r, 15, alert, BLUE)
        cheque_id = vals[0]
        put(ws, r, 16, FOLLOW_UP.get(cheque_id), YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 17, CLEARING_DUE.get(cheque_id), YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 18,
            f'=IF($A{r}="","",IF(OR({cond}),IF(AND(OR($I{r}="مودع بالبنك",$I{r}="مقدم للصرف"),$Q{r}<>""),$Q{r},$F{r}),""))',
            BLUE, DATEFMT, NORMAL, CENTER)
        put(ws, r, 19, f'=IF(OR($A{r}="",$I{r}<>"مرتجع"),"",{ASOF_REF}-$J{r})',
            BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 20,
            f'=IF(OR($A{r}="",$I{r}<>"مرتجع",$L{r}=""),0,'
            f'SUMIFS($G${FIRST}:$G${LAST},$B${FIRST}:$B${LAST},$L{r},'
            f'$I${FIRST}:$I${LAST},"<>مرتجع",$I${FIRST}:$I${LAST},"<>ملغي"))',
            BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 21, f'=IF(OR($A{r}="",$I{r}<>"مرتجع"),"",MAX(0,$G{r}-$T{r}))',
            BLUE, MONEY, NORMAL, CENTER)
        batch = DEPOSIT_BATCH.get(cheque_id, (None, None))
        put(ws, r, 22, CUSTODY.get(cheque_id), YELLOW)
        put(ws, r, 23, HANDOVER.get(cheque_id), YELLOW)
        put(ws, r, 24, batch[0], YELLOW, None, NORMAL, CENTER)
        put(ws, r, 25, batch[1], YELLOW, DATEFMT, NORMAL, CENTER)
        void = VOID_INFO.get(cheque_id, (None, None))
        stmt = STATEMENT.get(cheque_id, (None, None))
        stop = STOP_INFO.get(cheque_id, (None, None, None, None))
        put(ws, r, 26, PREPARED_BY.get(cheque_id), YELLOW)
        put(ws, r, 27, void[0], YELLOW)
        put(ws, r, 28, void[1], YELLOW)
        put(ws, r, 29, stmt[0], YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 30, stmt[1], YELLOW, MONEY, NORMAL, CENTER)
        cleared_label = "محصل" if title == RECV else "مصروف"
        put(ws, r, 31,
            f'=IF(OR($A{r}="",$I{r}<>"{cleared_label}",$AD{r}=""),"",$AD{r}-$G{r})',
            BLUE, MONEY2, NORMAL, CENTER)
        put(ws, r, 32, stop[0], YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 33, stop[1], YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 34, stop[2], YELLOW)
        put(ws, r, 35, stop[3], YELLOW, None, NORMAL, CENTER)
        put(ws, r, 36, IMAGE_REF.get(cheque_id), YELLOW)
        put(ws, r, 37, f'=IF($A{r}="",0,IFERROR(VALUE($B{r}),0))',
            BLUE, '#,##0;-#,##0;""', NORMAL, CENTER)
    add_list_validation(ws, '"' + ",".join(statuses) + '"', f"I{FIRST}:I{LAST}")
    add_list_validation(ws, f"'{SETTINGS}'!$A$11:$A$18", f"C{FIRST}:C{LAST}")
    dv = DataValidation(type="decimal", operator="greaterThan", formula1="0",
                        allow_blank=True, showErrorMessage=True)
    dv.error = "المبلغ يجب أن يكون أكبر من صفر"
    ws.add_data_validation(dv)
    dv.add(f"G{FIRST}:G{LAST}")
    ws.conditional_formatting.add(f"I{FIRST}:I{LAST}",
        FormulaRule(formula=[f'$I{FIRST}="مرتجع"'],
                    fill=PatternFill("solid", fgColor="F4CCCC"),
                    font=Font(bold=True, color="9C0006")))
    ws.conditional_formatting.add(f"O{FIRST}:O{LAST}",
        FormulaRule(formula=[f'ISNUMBER(SEARCH("⚠",O{FIRST}))'],
                    fill=PatternFill("solid", fgColor="FCE5CD"),
                    font=Font(bold=True, color="7A3B00")))
    ws.print_area = f"A1:AK{LAST}"
    return ws


def sumifs(sheet, col, *criteria):
    parts = [f"'{sheet}'!${col}${FIRST}:${col}${LAST}"]
    for ccol, crit in criteria:
        parts.append(f"'{sheet}'!${ccol}${FIRST}:${ccol}${LAST}")
        parts.append(crit)
    return "SUMIFS(" + ",".join(parts) + ")"


def countifs(sheet, *criteria):
    parts = []
    for ccol, crit in criteria:
        parts.append(f"'{sheet}'!${ccol}${FIRST}:${ccol}${LAST}")
        parts.append(crit)
    return "COUNTIFS(" + ",".join(parts) + ")"


def build():
    wb = Workbook()

    # ------------------------------------------------------------- شرح
    ws = wb.active
    ws.title = GUIDE
    setup_sheet(ws, GUIDE, [34, 96], landscape=False, tab=GOLD)
    title_block(ws, "سجل الشيكات والشيكات الآجلة — شرح",
                "Cheque Register & Post-Dated Cheque Control • بيانات SAMPLE خيالية فقط", 2)
    lines = [
        ("ما هذا الملف؟", "سجل لمراحل الشيكات الواردة من العملاء والصادرة للموردين: من الاستلام أو الإصدار حتى التحصيل أو الصرف، مع المرتجع والتظهير والإلغاء والاستحقاقات بالأسبوع وفحوص التوازن (الفرق لازم صفر)."),
        ("لمن؟", "محاسب أو مسؤول خزينة يتابع شيكات آجلة واردة وصادرة ويريد صورة أسبوعية واضحة: ماذا يستحق قريبا، ماذا ارتجع، وماذا لم يودع بعد."),
        ("الألوان", "الأصفر إدخال يدوي، والأزرق معادلات لا تكتب فوقها. الصفوف الاحتياطية مجهزة بمعادلات محروسة حتى الصف 63."),
        ("إعدادات", "غير تاريخ التقييم وحدود التنبيه (بلا إيداع / يستحق قريبا / أفق الصادر) من شيت إعدادات، وكل الشيتات تتحدث."),
        ("الشيكات الواردة", "حالاتها: مستلم ← مودع بالبنك ← محصل، أو مرتجع، أو مظهر للغير، أو ملغي. حدث الحالة وتاريخ الحالة عند كل خطوة."),
        ("الشيكات الصادرة", "حالاتها: تم إصداره (مصدر) ← مقدم للصرف ← مصروف، أو مرتجع، أو ملغي قبل التسليم."),
        ("المرتجع والبديل", "المرتجع يبقى في السجل بقيمته وملاحظة متابعته، واكتب رقم الشيك البديل في عمود «رابط بديل/أصل» في الشيكين معا."),
        ("الاستحقاقات بالأسبوع", "الشيكات القائمة فقط، مجمعة أسبوعيا من تاريخ التقييم، واردا وصادرا، مع صافي كل فترة."),
        ("لوحة المتابعة", "المؤشرات الرئيسية كلها معادلات SUMIFS/COUNTIFS من السجلين — لا أرقام ثابتة."),
        ("مقاصة وتخصيص v3", "المودع والمقدم في حساب وسيط للمقاصة حتى الحسم لا نقد بنك، والتخصيص فاتورة:مبلغ مع غير مخصص، وسلسلة التظهير حلقات بنوع وضمان، وسلسلة الاستبدال تربط المرتجع ببديله مع غير المغطى من غير مضاعفة."),
        ("توقعات المقاصة v4", "حركة بنك متوقعة أسبوعيا لأجل 90 يوما من تاريخ التقييم: وارد قائم متوقع دخوله وصادر قائم متوقع خروجه بالتاريخ البنكي المتوقع في السجلين، مع صافي تراكمي ورصيد متوقع من رصيد افتتاحي تدخله في اعدادات، وأدنى رصيد متوقع وتنبيه إن أصبح سالبا. توقعات مبنية على التواريخ المتوقعة وليست ضمانا من البنك."),
        ("أعمار المرتجعة v4", "الشيكات المرتجعة بأعمارها منذ تاريخ الارتجاع في فئات 0-7 و8-30 و31-60 وأكثر من 60 يوما، مع المغطى ببديل وغير المغطى وموعد المتابعة القادم، والمتأخر منه يظهر في تنبيه السجل."),
        ("حيازة ودفعات وخطر v4", "مكان حفظ كل شيك وارد قائم وسجل تسليمه، ودفعات الايداع لكل بنك وتاريخ باجمالي كل دفعة وفحص صفر، وخطر كل طرف من قائم ومرتجع ونسبة ارتجاع من المحسوم. رقم الشيك المكرر عبر بنوك مختلفة تحذير في التطبيق، والتكرار على نفس البنك ممنوع."),
        ("دفاتر وملغي وكشف وايقاف v5", "سجل كل دفتر شيكات صادر ببنكه واول ورقة واخر ورقة وحائزه في شيت دفاتر وملغي وكشف وايقاف، فتحسب المعادلات الاوراق المستخدمة والملغاة والمتبقية والورقة التالية والفجوات غير المفسرة من سجل الصادرة. الشيك الملغي يوثق في اعمدة المعد وسبب الالغاء ومعتمد الالغاء، ويجب ان يختلف المعتمد عن المعد، والورقة الملغاة مستهلكة ولا يعاد رقمها. لكل محصل او مصروف اكتب تاريخ سطر كشف البنك ومبلغه فيظهر الفرق وغير المطابق، وهي مطابقة سطر بسطر لا تسوية بنكية كاملة. ايقاف الصرف تعليمة بنكية على شيك صادر سلم فعلا بتاريخ وانتهاء وسبب ومرجع بنك، والالغاء وحده لا يوقف شيكا بيد المستفيد فراجع بنكك. مرجع صورة الشيك نص مرجعي فقط بلا رفع صور."),
        ("الرئيسية", "الشيت الاول فيه روابط لكل الشيتات ومؤشرات مختصرة، وفي كل شيت اخر رابط رجوع للرئيسية، وهذا الشرح اخر شيت."),
        ("فحوصات", "كل فرق يجب أن يكون 0.00: كل شيك في حالة واحدة، ومجموع الحالات يساوي إجمالي السجل."),
        ("إضافة شيك جديد", "املأ الصف الأصفر التالي في السجل المناسب (المعرف، الرقم، البنك، الطرف، التواريخ، المبلغ، الفاتورة، الحالة)."),
        ("النطاق بصدق", "أداة عرض وتعلم بمحفظة أعمال، ببيانات SAMPLE خيالية بالكامل — ليست بيانات شيكات أو بنوك حقيقية، وليست نظاما محاسبيا متكاملا، ولا استشارة مصرفية أو قانونية. لبيانات حقيقية راجع بنكك ومحاسبك المختص."),
        ("المؤلف", "أحمد عزت أحمد — محاسب، القاهرة وعن بعد · https://ahmedezzat72.github.io/ · https://github.com/ahmedezzat72"),
    ]
    for i, (a, b) in enumerate(lines):
        r = 4 + i
        put(ws, r, 1, a, LIGHT_FILL, font=BOLD)
        c = put(ws, r, 2, b)
        c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 34
    ws.freeze_panes = "A4"
    ws.print_area = f"A1:B{3 + len(lines)}"

    # ------------------------------------------------------------- إعدادات
    ws = wb.create_sheet(SETTINGS)
    setup_sheet(ws, SETTINGS, [44, 20, 62], landscape=False, tab=GOLD)
    title_block(ws, "إعدادات السجل", "أصفر = إدخال • كل الشيتات مرتبطة بهذه الخلايا", 3)
    settings = [
        ("تاريخ التقييم (As-of)", AS_OF, DATEFMT, "كل الاستحقاقات والتنبيهات محسوبة عند هذا التاريخ."),
        ("تنبيه بلا إيداع بعد (يوم)", 30, MONEY, "شيك وارد «مستلم» منذ أكثر من هذه المدة يظهر في التنبيهات."),
        ("يستحق قريبا خلال (يوم)", 7, MONEY, "أفق «هذا الأسبوع» للوارد القائم."),
        ("أفق الشيكات الصادرة (يوم)", 30, MONEY, "الصادر القائم المستحق خلال هذه المدة في اللوحة."),
        ("رصيد بنكي افتتاحي (يدخله المستخدم)", 0, MONEY, "اختياري لتوقعات المقاصة فقط، وقيمته في SAMPLE صفر. ليس رصيدا حقيقيا."),
    ]
    for i, (label, value, fmt, note) in enumerate(settings):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL, font=BOLD)
        put(ws, r, 2, value, YELLOW, fmt, BOLD, CENTER)
        put(ws, r, 3, note, font=SMALL)
    put(ws, 9, 1, "قوائم التحقق (تستخدم في قوائم البنك المنسدلة)", ACCENT_FILL, font=WHITE_BOLD)
    put(ws, 10, 1, "البنوك (SAMPLE)", HEAD_FILL, font=WHITE_BOLD, align=CENTER)
    put(ws, 10, 2, "حالات الوارد", HEAD_FILL, font=WHITE_BOLD, align=CENTER)
    put(ws, 10, 3, "حالات الصادر", HEAD_FILL, font=WHITE_BOLD, align=CENTER)
    for i in range(8):
        r = 11 + i
        put(ws, r, 1, BANKS[i] if i < len(BANKS) else None, YELLOW, align=CENTER)
        put(ws, r, 2, RECV_STATUSES[i] if i < len(RECV_STATUSES) else None, LIGHT_FILL, align=CENTER)
        put(ws, r, 3, ISS_STATUSES[i] if i < len(ISS_STATUSES) else None, LIGHT_FILL, align=CENTER)
    ws.freeze_panes = "A4"
    ws.print_area = "A1:C18"

    # ------------------------------------------------------------- السجلان
    build_register(wb, RECV, RECEIVED, RECV_STATUSES, ["مستلم", "مودع بالبنك"],
                   "الساحب (العميل)", TEAL2)
    build_register(wb, ISS, ISSUED, ISS_STATUSES, ["مصدر", "مقدم للصرف"],
                   "المستفيد (المورد)", GOLD)

    # ------------------------------------------------- الاستحقاقات بالأسبوع
    ws = wb.create_sheet(CAL)
    setup_sheet(ws, CAL, [30, 18, 13, 18, 13, 18], landscape=False, tab=TEAL2)
    title_block(ws, "الاستحقاقات بالأسبوع — الشيكات القائمة أسبوعيا",
                "وارد قائم (مستلم/مودع) وصادر قائم (مصدر/مقدم) من تاريخ التقييم في إعدادات", 6)
    header_row(ws, 3, ["فترة الاستحقاق", "وارد قائم (ج.م)", "عدد الوارد",
                       "صادر قائم (ج.م)", "عدد الصادر", "صافي الفترة (ج.م)"])
    ws.auto_filter.ref = None
    buckets = [
        ("متأخرة الاستحقاق", None, -1),
        ("هذا الأسبوع (0-7 أيام)", 0, 7),
        ("الأسبوع الثاني (8-14 يوما)", 8, 14),
        ("الأسبوع الثالث (15-21 يوما)", 15, 21),
        ("حتى 30 يوما (22-30 يوما)", 22, 30),
        ("بعد 30 يوما", 31, None),
    ]
    for i, (label, lo, hi) in enumerate(buckets):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        for col, sheet in ((2, RECV), (4, ISS)):
            crit = [("M", '">0"')]
            if lo is not None:
                crit.append(("F", f'">="&{ASOF_REF}+{lo}'))
            if hi is not None:
                crit.append(("F", f'"<="&{ASOF_REF}+{hi}'))
            put(ws, r, col, "=" + sumifs(sheet, "M", *crit), BLUE, MONEY, BOLD, CENTER)
            put(ws, r, col + 1, "=" + countifs(sheet, *crit), BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 6, f"=B{r}-D{r}", BLUE, MONEY, BOLD, CENTER)
    r = 10
    put(ws, r, 1, "الإجمالي القائم", ACCENT_FILL, font=WHITE_BOLD)
    for col in (2, 3, 4, 5, 6):
        letter = get_column_letter(col)
        fmt = MONEY
        put(ws, r, col, f"=SUM({letter}4:{letter}9)", BLUE, fmt, BOLD, CENTER)
    put(ws, 12, 1, "فحص: إجمالي التقويم الوارد − قائم الوارد في اللوحة", LIGHT_FILL, font=BOLD)
    put(ws, 12, 2, f"=B10-'{DASH}'!B4", BLUE, MONEY2, BOLD, CENTER)
    put(ws, 13, 1, "فحص: إجمالي التقويم الصادر − قائم الصادر في اللوحة", LIGHT_FILL, font=BOLD)
    put(ws, 13, 2, f"=D10-'{DASH}'!B5", BLUE, MONEY2, BOLD, CENTER)
    ws.print_area = "A1:F13"

    # ------------------------------------------------------ لوحة المتابعة
    ws = wb.create_sheet(DASH)
    setup_sheet(ws, DASH, [42, 20, 14, 52], landscape=False, tab=GOLD)
    title_block(ws, "لوحة متابعة الشيكات",
                "كل القيم معادلات SUMIFS/COUNTIFS من السجلين عند تاريخ التقييم في إعدادات • SAMPLE", 4)
    header_row(ws, 3, ["المؤشر", "القيمة (ج.م)", "العدد", "طريقة الحساب"])
    ws.auto_filter.ref = None
    recv_out = f"SUM('{RECV}'!$M${FIRST}:$M${LAST})"
    iss_out = f"SUM('{ISS}'!$M${FIRST}:$M${LAST})"
    kpis = [
        ("شيكات واردة قائمة (مستلم + مودع)", f"={recv_out}",
         "=" + countifs(RECV, ("M", '">0"')), "عمود «مبلغ قائم» في سجل الواردة"),
        ("شيكات صادرة قائمة (مصدر + مقدم)", f"={iss_out}",
         "=" + countifs(ISS, ("M", '">0"')), "عمود «مبلغ قائم» في سجل الصادرة"),
        ("صافي مركز الشيكات", "=B4-B5", None, "قائم وارد − قائم صادر"),
        ("وارد يستحق هذا الأسبوع",
         "=" + sumifs(RECV, "M", ("F", f'">="&{ASOF_REF}'), ("F", f'"<="&{ASOF_REF}+{SOON_REF}')),
         "=" + countifs(RECV, ("M", '">0"'), ("F", f'">="&{ASOF_REF}'), ("F", f'"<="&{ASOF_REF}+{SOON_REF}')),
         "قائم وارد باستحقاق من اليوم حتى حد «قريبا»"),
        ("وارد متأخر ولم يودع بعد",
         "=" + sumifs(RECV, "G", ("I", '"مستلم"'), ("F", f'"<"&{ASOF_REF}')),
         "=" + countifs(RECV, ("I", '"مستلم"'), ("F", f'"<"&{ASOF_REF}')),
         "حالة «مستلم» وتجاوز تاريخ الاستحقاق"),
        ("وارد بلا إيداع منذ أكثر من الحد",
         "=" + sumifs(RECV, "G", ("I", '"مستلم"'), ("E", f'"<"&{ASOF_REF}-{STALE_REF}')),
         "=" + countifs(RECV, ("I", '"مستلم"'), ("E", f'"<"&{ASOF_REF}-{STALE_REF}')),
         "«مستلم» وتاريخ إصداره أقدم من حد التنبيه"),
        ("شيكات واردة مرتجعة",
         "=" + sumifs(RECV, "G", ("I", '"مرتجع"')),
         "=" + countifs(RECV, ("I", '"مرتجع"')), "تحتاج متابعة وشيكا بديلا أو تسوية"),
        ("شيكات صادرة مرتجعة",
         "=" + sumifs(ISS, "G", ("I", '"مرتجع"')),
         "=" + countifs(ISS, ("I", '"مرتجع"')), "تسوية فورية مع المورد ومراجعة الرصيد"),
        ("إجمالي المرتجع (وارد + صادر)", "=B10+B11", "=C10+C11", "مجموع الصفين السابقين"),
        ("صادر يستحق خلال أفق الإعدادات",
         "=" + sumifs(ISS, "M", ("F", f'">="&{ASOF_REF}'), ("F", f'"<="&{ASOF_REF}+{HORIZON_REF}')),
         "=" + countifs(ISS, ("M", '">0"'), ("F", f'">="&{ASOF_REF}'), ("F", f'"<="&{ASOF_REF}+{HORIZON_REF}')),
         "قائم صادر ضمن الأفق — جهز الرصيد"),
        ("وارد محصل (منذ بداية السجل)",
         "=" + sumifs(RECV, "G", ("I", '"محصل"')),
         "=" + countifs(RECV, ("I", '"محصل"')), "اكتملت دورته بالإيداع والتحصيل"),
        ("وارد مظهر للغير",
         "=" + sumifs(RECV, "G", ("I", '"مظهر للغير"')),
         "=" + countifs(RECV, ("I", '"مظهر للغير"')), "خرج من الخزنة بالتظهير"),
        ("صادر مصروف (منذ بداية السجل)",
         "=" + sumifs(ISS, "G", ("I", '"مصروف"')),
         "=" + countifs(ISS, ("I", '"مصروف"')), "خصمه البنك من الحساب"),
        ("إجمالي الوارد في السجل", f"=SUM('{RECV}'!$G${FIRST}:$G${LAST})",
         f"=COUNTA('{RECV}'!$A${FIRST}:$A${LAST})", "كل الحالات"),
        ("إجمالي الصادر في السجل", f"=SUM('{ISS}'!$G${FIRST}:$G${LAST})",
         f"=COUNTA('{ISS}'!$A${FIRST}:$A${LAST})", "كل الحالات"),
    ]
    for i, (label, formula, count_formula, note) in enumerate(kpis):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, MONEY, BOLD, CENTER)
        if count_formula:
            put(ws, r, 3, count_formula, BLUE, MONEY, NORMAL, CENTER)
        else:
            put(ws, r, 3, "—", BLUE, None, NORMAL, CENTER)
        put(ws, r, 4, note, font=SMALL)
    ws.conditional_formatting.add("B8:B12",
        CellIsRule(operator="greaterThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="F4CCCC"),
                   font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:D{3 + len(kpis)}"

    # ------------------------------------------------- مقاصة وتخصيص v3
    ws = wb.create_sheet(V3)
    setup_sheet(ws, V3, [24, 18, 34, 18, 18, 18, 52], landscape=True, tab=GOLD)
    title_block(ws, "الحساب الوسيط للمقاصة والتخصيص وسلاسل التظهير والاستبدال — v3",
                "المودع والمقدم وسيط حتى الحسم • التخصيص لا يتجاوز الشيك • الاستبدال لا يضاعف الاصل • SAMPLE", 7)
    header_row(ws, 3, ["القسم", "رقم الشيك", "الطرف / حساب الوسيط", "مبلغ الشيك", "مخصص / مغطى", "غير مخصص / غير مغطى", "التفصيل"])
    ws.auto_filter.ref = None
    v3rows = [
        ("حساب وسيط للمقاصة وارد", "771915", "شيكات تحت التحصيل", 28000, None, None, "مودع 2026-12-24، تحصيل أو خصم متوقع 2026-12-28"),
        ("حساب وسيط للمقاصة وارد", "448812", "شيكات تحت التحصيل", 16400, None, None, "مودع 26/12/2026، تحصيل أو خصم متوقع 29/12/2026"),
        ("حساب وسيط للمقاصة صادر", "500109", "شيكات صادرة تحت المقاصة", 29800, None, None, "مقدم 2026-12-24، تحصيل أو خصم متوقع 2026-12-28"),
        ("تخصيص", "884120", "شركة الأفق للتجارة", 85000, 85000, "=D7-E7", "INV-S-301:60000;INV-S-302:25000"),
        ("تخصيص", "884135", "شركة الأفق للتجارة", 42000, 30000, "=D8-E8", "INV-S-318:30000"),
        ("تخصيص", "771915", "مؤسسة الربيع للأغذية", 28000, 28000, "=D9-E9", "INV-S-331:28000"),
        ("تخصيص", "664018", "مكتبات المعرفة", 19500, 19500, "=D10-E10", "INV-S-298:19500"),
        ("تخصيص", "500101", "مورد التغليف الحديث", 44000, 40000, "=D11-E11", "PUR-S-410:40000"),
        ("تخصيص", "500109", "مورد التغليف الحديث", 29800, 29800, "=D12-E12", "PUR-S-402:29800"),
        ("سلسلة تظهير", "664018", "مورد التغليف الحديث", 19500, None, None, "1. ناقل للملكية 2026-11-25 مع ضمان"),
        ("سلسلة استبدال", "330741 ← 330755", "مجموعة التلال للتوزيع", 47000, 47000, "=D14-E14", "مرتجع غطاه بديل قائم بالكامل"),
        ("سلسلة استبدال", "221540", "شركة البرج للإلكترونيات", 33000, 0, "=D15-E15", "مرتجع بلا بديل بعد"),
        ("سلسلة استبدال", "500106", "شركة النظافة الشاملة", 14200, 0, "=D16-E16", "صادر مرتجع بلا بديل بعد"),
    ]
    for i,row in enumerate(v3rows):
        r=4+i
        for col,val in enumerate(row,1):
            fmt=MONEY if col in (4,5,6) and val is not None else None
            fill=BLUE if isinstance(val,str) and val.startswith("=") else (LIGHT_FILL if i%2==0 else None)
            put(ws,r,col,val,fill,fmt,BOLD if col<=2 else NORMAL,CENTER if col in (2,4,5,6) else RIGHT)
    put(ws,18,1,"فحص وسيط وارد − مودع السجل",LIGHT_FILL,font=BOLD)
    put(ws,18,4,"=SUM(D4:D5)-"+sumifs(RECV,"G",("I",'"مودع بالبنك"')),BLUE,MONEY2,BOLD,CENTER)
    put(ws,19,1,"فحص وسيط صادر − مقدم السجل",LIGHT_FILL,font=BOLD)
    put(ws,19,4,"=D6-"+sumifs(ISS,"G",("I",'"مقدم للصرف"')),BLUE,MONEY2,BOLD,CENTER)
    put(ws,20,1,"إجمالي مخصص",LIGHT_FILL,font=BOLD)
    put(ws,20,5,"=SUM(E7:E12)",BLUE,MONEY,BOLD,CENTER)
    put(ws,20,6,"=SUM(F7:F12)",BLUE,MONEY,BOLD,CENTER)
    ws.freeze_panes="A4"; ws.print_area="A1:G20"

    # ------------------------------------------- توقعات المقاصة v4
    ws = wb.create_sheet(FORECAST)
    setup_sheet(ws, FORECAST, [20, 14, 14, 18, 18, 18, 18, 18], landscape=True, tab=TEAL2)
    title_block(ws, "توقعات حركة البنك من المقاصة — 90 يوما أسبوعيا",
                "وارد وصادر قائم بالتاريخ البنكي المتوقع • توقعات مبنية على التواريخ المتوقعة وليست ضمانا من البنك • SAMPLE", 8)
    header_row(ws, 3, ["الفترة", "من", "إلى", "وارد متوقع (ج.م)", "صادر متوقع (ج.م)",
                       "صافي الفترة (ج.م)", "صافي تراكمي (ج.م)", "رصيد متوقع (ج.م)"])
    ws.auto_filter.ref = None
    for i in range(13):
        r = 4 + i
        put(ws, r, 1, f"أسبوع {i + 1}", LIGHT_FILL if i % 2 == 0 else None, font=BOLD, align=CENTER)
        put(ws, r, 2, f"={ASOF_REF}+{i * 7}", BLUE, DATEFMT, NORMAL, CENTER)
        put(ws, r, 3, f"=MIN(B{r}+6,{ASOF_REF}+89)", BLUE, DATEFMT, NORMAL, CENTER)
        for col, sheet in ((4, RECV), (5, ISS)):
            crit = [("M", '">0"'), ("R", f'"<="&C{r}')]
            if i > 0:
                crit.append(("R", f'">="&B{r}'))
            put(ws, r, col, "=" + sumifs(sheet, "G", *crit), BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 6, f"=D{r}-E{r}", BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 7, f"=SUM($F$4:F{r})", BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 8, f"={OPENING_REF}+G{r}", BLUE, MONEY, BOLD, CENTER)
    put(ws, 17, 1, "الإجمالي خلال 90 يوما", ACCENT_FILL, font=WHITE_BOLD, align=CENTER)
    for col in (4, 5, 6):
        letter = get_column_letter(col)
        put(ws, 17, col, f"=SUM({letter}4:{letter}16)", BLUE, MONEY, BOLD, CENTER)
    put(ws, 17, 7, "=G16", BLUE, MONEY, BOLD, CENTER)
    put(ws, 17, 8, "=H16", BLUE, MONEY, BOLD, CENTER)
    summary = [
        (19, "رصيد بنكي افتتاحي (يدخله المستخدم، من اعدادات)", f"={OPENING_REF}", MONEY),
        (20, "أدنى رصيد متوقع في نهاية أسبوع", "=MIN(H4:H16)", MONEY),
        (21, "تاريخ نهاية أسبوع أدنى رصيد متوقع", "=INDEX(C4:C16,MATCH(D20,H4:H16,0))", DATEFMT),
        (22, "تنبيه الرصيد المتوقع السالب",
         '=IF(D20<0,"تحذير: الرصيد المتوقع يصبح سالبا","لا رصيد متوقع سالب في الأجل")', None),
        (23, "وارد قائم خارج الأجل (بعد 90 يوما)",
         "=" + sumifs(RECV, "G", ("M", '">0"'), ("R", f'">"&{ASOF_REF}+89')), MONEY),
        (24, "صادر قائم خارج الأجل (بعد 90 يوما)",
         "=" + sumifs(ISS, "G", ("M", '">0"'), ("R", f'">"&{ASOF_REF}+89')), MONEY),
    ]
    for r, label, formula, fmt in summary:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        put(ws, r, 1, label, LIGHT_FILL, font=BOLD)
        put(ws, r, 4, formula, BLUE, fmt, BOLD, CENTER)
    ws.merge_cells("A26:H26")
    put(ws, 26, 1, "ملاحظة: ما فات موعده البنكي المتوقع يدخل في الأسبوع الاول. التوقعات من شيكات هذا السجل فقط ولا تشمل أي حركة بنكية أخرى.",
        font=SMALL)
    ws.conditional_formatting.add("H4:H16",
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=PatternFill("solid", fgColor="F4CCCC"),
                   font=Font(bold=True, color="9C0006")))
    ws.freeze_panes = "A4"
    ws.print_area = "A1:H26"

    # ------------------------------------------- أعمار المرتجعة v4
    ws = wb.create_sheet(AGING)
    setup_sheet(ws, AGING, [22, 14, 28, 14, 14, 16, 16, 16, 16, 14, 14],
                landscape=True, tab=GOLD)
    title_block(ws, "أعمار متابعة الشيكات المرتجعة",
                "الأيام منذ تاريخ الارتجاع • مغطى ببديل وغير مغطى من غير مضاعفة الأصل • SAMPLE", 11)
    header_row(ws, 3, ["الفئة العمرية", "عدد الشيكات", "قيمة المرتجعة (ج.م)", "غير مغطى (ج.م)"])
    ws.auto_filter.ref = None
    age_buckets = [("0-7 أيام", 0, 7), ("8-30 يوما", 8, 30),
                   ("31-60 يوما", 31, 60), ("أكثر من 60 يوما", 61, None)]
    for i, (label, lo, hi) in enumerate(age_buckets):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD, align=CENTER)
        crit = [("I", '"مرتجع"'), ("S", f'">={lo}"')]
        if hi is not None:
            crit.append(("S", f'"<={hi}"'))
        put(ws, r, 2, "=" + countifs(RECV, *crit) + "+" + countifs(ISS, *crit),
            BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 3, "=" + sumifs(RECV, "G", *crit) + "+" + sumifs(ISS, "G", *crit),
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 4, "=" + sumifs(RECV, "U", *crit) + "+" + sumifs(ISS, "U", *crit),
            BLUE, MONEY, BOLD, CENTER)
    put(ws, 8, 1, "الإجمالي", ACCENT_FILL, font=WHITE_BOLD, align=CENTER)
    for col in (2, 3, 4):
        letter = get_column_letter(col)
        put(ws, 8, col, f"=SUM({letter}4:{letter}7)", BLUE, MONEY, BOLD, CENTER)
    header_row(ws, 10, ["الشيك", "النوع", "الطرف", "تاريخ الارتجاع", "أيام منذ الارتجاع",
                        "الفئة", "المبلغ (ج.م)", "مغطى ببديل", "غير مغطى",
                        "موعد المتابعة", "متابعة متأخرة"])
    detail = [
        ("221540", "وارد", "شركة البرج للإلكترونيات", date(2026,10,3), 33000, 0, date(2026,12,10)),
        ("771940", "وارد", "مؤسسة الربيع للأغذية", date(2026,11,22), 18600, 0, date(2026,12,20)),
        ("330741", "وارد", "مجموعة التلال للتوزيع", date(2026,12,2), 47000, 47000, date(2026,12,28)),
        ("500106", "صادر", "شركة النظافة الشاملة", date(2026,12,21), 14200, 0, date(2026,12,29)),
    ]
    for i, (no, kind, party, status_date, amount, covered, follow) in enumerate(detail):
        r = 11 + i
        put(ws, r, 1, no, LIGHT_FILL if i % 2 == 0 else None, font=BOLD, align=CENTER)
        put(ws, r, 2, kind, align=CENTER)
        put(ws, r, 3, party)
        put(ws, r, 4, status_date, None, DATEFMT, NORMAL, CENTER)
        put(ws, r, 5, f"={ASOF_REF}-D{r}", BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 6, f'=IF(E{r}<=7,"0-7 أيام",IF(E{r}<=30,"8-30 يوما",'
                      f'IF(E{r}<=60,"31-60 يوما","أكثر من 60 يوما")))',
            BLUE, None, NORMAL, CENTER)
        put(ws, r, 7, amount, None, MONEY, BOLD, CENTER)
        put(ws, r, 8, covered, None, MONEY, NORMAL, CENTER)
        put(ws, r, 9, f"=MAX(0,G{r}-H{r})", BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 10, follow, YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 11, f'=IF(AND(J{r}<>"",J{r}<{ASOF_REF}),"متأخرة","لا")',
            BLUE, None, BOLD, CENTER)
    put(ws, 16, 1, "فحص: إجمالي فئات الأعمار − مرتجعة اللوحة", LIGHT_FILL, font=BOLD)
    ws.merge_cells("A16:B16")
    put(ws, 16, 3, f"=C8-'{DASH}'!B12", BLUE, MONEY2, BOLD, CENTER)
    put(ws, 17, 1, "فحص: غير مغطى الفئات − غير مغطى التفصيل", LIGHT_FILL, font=BOLD)
    ws.merge_cells("A17:B17")
    put(ws, 17, 3, "=D8-SUM(I11:I14)", BLUE, MONEY2, BOLD, CENTER)
    ws.freeze_panes = "A4"
    ws.print_area = "A1:K17"


    # --------------------------------- حيازة ودفعات الايداع وخطر الطرف v4
    ws = wb.create_sheet(CUSTODY_SHEET)
    setup_sheet(ws, CUSTODY_SHEET, [34, 20, 18, 20, 20, 20, 44],
                landscape=True, tab=TEAL2)
    title_block(ws, "الحيازة ودفعات الايداع وخطر الطرف — v4",
                "حيازة منفصلة عن الحالة • دفعة لكل بنك وتاريخ • نسبة ارتجاع من المحسوم • SAMPLE", 7)
    header_row(ws, 3, ["المؤشر / القسم", "القيمة (ج.م)", "العدد", "قائم", "مرتجع",
                       "نسبة الارتجاع %", "التفصيل"])
    ws.auto_filter.ref = None
    held = f"SUM('{RECV}'!$M${FIRST}:$M${LAST})"
    missing = sumifs(RECV, "M", ("M", '">0"'), ("V", '""'))
    eligible = ("=" + sumifs(RECV, "G", ("I", '"مودع بالبنك"')) + "+"
                + sumifs(RECV, "G", ("I", '"محصل"')))
    batched = ("=" + sumifs(RECV, "G", ("I", '"مودع بالبنك"'), ("X", '"<>"')) + "+"
               + sumifs(RECV, "G", ("I", '"محصل"'), ("X", '"<>"')))
    custody_rows = [
        ("وارد قائم في الحيازة", f"={held}",
         "=" + countifs(RECV, ("M", '">0"')), "عمود مبلغ قائم في سجل الواردة"),
        ("وارد قائم بلا مكان حفظ", f"={missing}",
         "=" + countifs(RECV, ("M", '">0"'), ("V", '""')),
         "في SAMPLE شيك واحد متأخر بلا مكان حفظ للتنبيه"),
        ("مودع او محصل (مؤهل لدفعة ايداع)", eligible,
         "=" + countifs(RECV, ("I", '"مودع بالبنك"')) + "+"
         + countifs(RECV, ("I", '"محصل"')), "مودع بالبنك + محصل في سجل الواردة"),
        ("اجمالي دفعات الايداع", batched,
         "=" + countifs(RECV, ("X", '"<>"')), "شيكات واردة لها رقم دفعة ايداع"),
        ("مودع او محصل بلا دفعة ايداع", "=B6-B7", None, "المؤهل ناقص المجمع في دفعات"),
        ("فحص دفعات الايداع (الفرق لازم صفر)", "=B6-B7-B8", None,
         "المؤهل = دفعات + بلا دفعة"),
    ]
    for i, (label, formula, count_f, note) in enumerate(custody_rows):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, MONEY2 if i == 5 else MONEY, BOLD, CENTER)
        put(ws, r, 3, count_f if count_f else "—", BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 7, note, font=SMALL)
    put(ws, 11, 1, "دفعات الايداع في SAMPLE", ACCENT_FILL, font=WHITE_BOLD)
    for i, (batch_name, bank, dep_date) in enumerate([
            ("DEP-S-01", "بنك الشروق", date(2026, 12, 24)),
            ("DEP-S-02", "بنك الرمال", date(2026, 12, 26))]):
        r = 12 + i
        put(ws, r, 1, batch_name, LIGHT_FILL, font=BOLD, align=CENTER)
        put(ws, r, 2, "=" + sumifs(RECV, "G", ("X", f'"{batch_name}"')),
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 3, "=" + countifs(RECV, ("X", f'"{batch_name}"')),
            BLUE, MONEY, NORMAL, CENTER)
        put(ws, r, 7, f"{bank} — تاريخ الايداع {dep_date.strftime('%d/%m/%Y')}",
            font=SMALL)
    put(ws, 15, 1, "خطر الطرف (امثلة SAMPLE بمعادلات من السجلين)",
        ACCENT_FILL, font=WHITE_BOLD)
    risk_parties = [("شركة الأفق للتجارة", RECV), ("مؤسسة الربيع للأغذية", RECV),
                    ("شركة البرج للإلكترونيات", RECV),
                    ("مجموعة التلال للتوزيع", RECV), ("مورد التغليف الحديث", ISS)]
    for i, (party, sheet) in enumerate(risk_parties):
        r = 16 + i
        put(ws, r, 1, party, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 4, "=" + sumifs(sheet, "M", ("D", f'"{party}"')),
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 5, "=" + sumifs(sheet, "G", ("D", f'"{party}"'), ("I", '"مرتجع"')),
            BLUE, MONEY, BOLD, CENTER)
        cleared = sumifs(sheet, "G", ("D", f'"{party}"'),
                         ("I", '"محصل"' if sheet == RECV else '"مصروف"'))
        put(ws, r, 6, f'=IF(({cleared}+E{r})=0,"لا محسوم بعد",E{r}/({cleared}+E{r}))',
            BLUE, '0.0%', BOLD, CENTER)
        put(ws, r, 2, f"=D{r}+E{r}", BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 7, "التعرض = قائم + مرتجع، والنسبة من المحسوم (محصل او مصروف + مرتجع)",
            font=SMALL)
    ws.merge_cells("A22:G22")
    put(ws, 22, 1, "رقم الشيك المكرر على بنوك مختلفة تحذير في تطبيق الويب، والتكرار على نفس البنك ممنوع. "
                   "سجل التسليم في عمود سجل الواردة بصيغة التاريخ|من|الى|ملاحظة.",
        font=SMALL)
    ws.freeze_panes = "A4"
    ws.print_area = "A1:G22"

    # --------------------------- دفاتر وملغي وكشف وايقاف v5
    ws = wb.create_sheet(BOOKS_SHEET)
    setup_sheet(ws, BOOKS_SHEET,
                [22, 18, 13, 13, 14, 26, 12, 12, 12, 12, 16, 14, 14],
                landscape=True, tab=GOLD)
    title_block(ws, "دفاتر الشيكات والملغي وكشف البنك وايقاف الصرف — v5",
                "اوراق كل دفتر من سجل الصادرة • ملغي بسبب ومعتمد مختلف عن المعد • مطابقة سطر كشف • ايقاف صرف • SAMPLE", 13)
    header_row(ws, 3, ["رقم او كود دفتر الشيكات", "بنك الدفتر", "اول ورقة",
                       "اخر ورقة", "تاريخ استلام الدفتر", "حائز الدفتر",
                       "كل الاوراق", "مستخدمة", "ملغاة", "متبقية",
                       "الورقة التالية", "فجوات غير مفسرة", "فحص الاوراق"])
    ws.auto_filter.ref = None
    for i in range(5):
        r = 4 + i
        book = CHEQUE_BOOKS[i] if i < len(CHEQUE_BOOKS) else (None,) * 6
        put(ws, r, 1, book[0], YELLOW, None, BOLD, CENTER)
        put(ws, r, 2, book[1], YELLOW, None, NORMAL, CENTER)
        put(ws, r, 3, book[2], YELLOW, MONEY, NORMAL, CENTER)
        put(ws, r, 4, book[3], YELLOW, MONEY, NORMAL, CENTER)
        put(ws, r, 5, book[4], YELLOW, DATEFMT, NORMAL, CENTER)
        put(ws, r, 6, book[5], YELLOW)
        q = chr(34)
        in_range = (f"'{ISS}'!$C${FIRST}:$C${LAST},$B{r},"
                    f"'{ISS}'!$AK${FIRST}:$AK${LAST},{q}>={q}&$C{r},"
                    f"'{ISS}'!$AK${FIRST}:$AK${LAST},{q}<={q}&$D{r}")
        max_leaf = (f"SUMPRODUCT(MAX(('{ISS}'!$C${FIRST}:$C${LAST}=$B{r})*"
                    f"('{ISS}'!$AK${FIRST}:$AK${LAST}>=$C{r})*"
                    f"('{ISS}'!$AK${FIRST}:$AK${LAST}<=$D{r})*"
                    f"'{ISS}'!$AK${FIRST}:$AK${LAST}))")
        put(ws, r, 7, f'=IF($A{r}="","",$D{r}-$C{r}+1)', BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 8, f'=IF($A{r}="","",COUNTIFS({in_range},'
                      f"'{ISS}'!$I${FIRST}:$I${LAST},\"<>ملغي\"))",
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 9, f'=IF($A{r}="","",COUNTIFS({in_range},'
                      f"'{ISS}'!$I${FIRST}:$I${LAST},\"ملغي\"))",
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 10, f'=IF($A{r}="","",MAX(0,$G{r}-$H{r}-$I{r}))',
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 12,
            f'=IF($A{r}="","",IF(($H{r}+$I{r})=0,0,MAX(0,({max_leaf}-$C{r}+1)-$H{r}-$I{r})))',
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 11,
            f'=IF($A{r}="","",IF($J{r}=0,"لا توجد — الدفتر منتهي",'
            f'IF($L{r}>0,"راجع الفجوات",'
            f'IF(($H{r}+$I{r})=0,$C{r},{max_leaf}+1))))',
            BLUE, MONEY, BOLD, CENTER)
        put(ws, r, 13, f'=IF($A{r}="","",$G{r}-$H{r}-$I{r}-$J{r})',
            BLUE, MONEY2, BOLD, CENTER)
    put(ws, 10, 1, "ملخص الملغي وكشف البنك وايقاف الصرف (معادلات من السجلين)",
        ACCENT_FILL, font=WHITE_BOLD)
    ws.merge_cells("A10:M10")

    def sp(sheet, *conds):
        return "SUMPRODUCT(" + "*".join(
            f"('{sheet}'!${c}${FIRST}:${c}${LAST}{op})" for c, op in conds) + ")"

    def cleared_sp(*extra):
        return ("=" + sp(RECV, ("I", '="محصل"'), *extra) + "+"
                + sp(ISS, ("I", '="مصروف"'), *extra))

    def cleared_sumifs(col, *extra):
        return ("=" + sumifs(RECV, col, ("I", '"محصل"'), *extra) + "+"
                + sumifs(ISS, col, ("I", '"مصروف"'), *extra))

    matched = ("=" + sp(RECV, ("I", '="محصل"'), ("AC", '<>""'),
                        ("AE", '<>""'), ("AE", ">-0.005"), ("AE", "<0.005"))
               + "+" + sp(ISS, ("I", '="مصروف"'), ("AC", '<>""'),
                          ("AE", '<>""'), ("AE", ">-0.005"), ("AE", "<0.005")))
    diff_rows = ("=" + sp(RECV, ("I", '="محصل"'), ("AC", '<>""'),
                          ("AE", '<>""'))
                 + "+" + sp(ISS, ("I", '="مصروف"'), ("AC", '<>""'),
                            ("AE", '<>""')) + "-G20")

    def complete_void_for(sheet):
        q = chr(34)
        rng = lambda col: f"'{sheet}'!${col}${FIRST}:${col}${LAST}"
        return (f"SUMPRODUCT(({rng('I')}={q}ملغي{q})*({rng('AA')}<>{q}{q})*"
                f"({rng('AB')}<>{q}{q})*({rng('Z')}<>{q}{q})*"
                f"({rng('AB')}<>{rng('Z')}))")

    complete_void = "=" + complete_void_for(RECV) + "+" + complete_void_for(ISS)
    def active_stop(with_amount):
        q = chr(34)
        rng = lambda col: f"'{ISS}'!${col}${FIRST}:${col}${LAST}"
        core = (f"({rng('AF')}<>{q}{q})*"
                f"(({rng('AG')}={q}{q})+({rng('AG')}>={ASOF_REF}))*"
                f"(({rng('I')}={q}مصدر{q})+({rng('I')}={q}مقدم للصرف{q}))")
        if with_amount:
            core += f"*{rng('G')}"
        return f"=SUMPRODUCT({core})"

    stop_total_minus_active = (
        f"=COUNTIFS('{ISS}'!$AF${FIRST}:$AF${LAST},{chr(34)}<>{chr(34)})-G24")

    summary_rows = [
        ("كل اوراق الدفاتر المسجلة", "=SUM(G4:G8)", None, "مجموع نطاقات الدفاتر اعلاه"),
        ("اوراق مستخدمة", "=SUM(H4:H8)", None, "شيكات صادرة داخل نطاق دفترها وليست ملغاة"),
        ("اوراق ملغاة مستهلكة", "=SUM(I4:I8)", None, "الورقة الملغاة لا يعاد استخدام رقمها"),
        ("اوراق متبقية", "=SUM(J4:J8)", None, "اطلب دفترا جديدا قبل نفاد المتبقي"),
        ("فجوات اوراق غير مفسرة", "=SUM(L4:L8)", None, "ارقام قفزت بلا شيك ولا الغاء — تراجع"),
        ("فحص الاوراق (الفرق لازم صفر)", "=SUM(M4:M8)", None,
         "كل الاوراق = مستخدمة + ملغاة + متبقية"),
        ("سجل الملغي: عدد الشيكات الملغاة",
         "=" + countifs(RECV, ("I", '"ملغي"')) + "+"
         + countifs(ISS, ("I", '"ملغي"')),
         "=" + sumifs(RECV, "G", ("I", '"ملغي"')) + "+"
         + sumifs(ISS, "G", ("I", '"ملغي"')), "وارد وصادر ملغي بقيمته"),
        ("ملغي مكتمل التوثيق (سبب ومعتمد مختلف عن المعد)", complete_void,
         "=G17-G18", "العمود التالي هو الناقص الذي يراجع"),
        ("محصل ومصروف", cleared_sp(), cleared_sumifs("G"),
         "اساس مطابقة سطر كشف البنك"),
        ("مطابق لسطر كشف البنك", matched,
         None, "بتاريخ ومبلغ كشف وفرق صفر"),
        ("بفرق عن سطر كشف البنك", diff_rows,
         "=" + sumifs(RECV, "AE", ("I", '"محصل"')) + "+"
         + sumifs(ISS, "AE", ("I", '"مصروف"')),
         "مجموع فروق الكشف، وفي SAMPLE فرق واحد"),
        ("محصل ومصروف غير مطابق بعد", "=G19-G20-G21",
         None, "بلا تاريخ او مبلغ سطر كشف"),
        ("فحص مطابقة كشف البنك (الفرق لازم صفر)", "=G19-G20-G21-G22", None,
         "محصل ومصروف = مطابق + بفرق + غير مطابق"),
        ("تعليمات ايقاف صرف سارية", active_stop(False), active_stop(True),
         "على شيك صادر قائم ولم تنته تعليمته عند تاريخ التقييم"),
        ("ايقاف صرف منتهي او مغلق", stop_total_minus_active, None,
         "المنتهي يراجع مع البنك قبل اي شيك بديل"),
    ]
    for i, (label, value, amount, note) in enumerate(summary_rows):
        r = 11 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 7, value, BLUE, MONEY2 if "فحص" in label else MONEY,
            BOLD, CENTER)
        put(ws, r, 8, amount if amount else "—", BLUE, MONEY, NORMAL, CENTER)
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=13)
        put(ws, r, 9, note, font=SMALL)
    ws.freeze_panes = "A4"
    ws.print_area = "A1:M25"

    # ------------------------------------------------------------- فحوصات
    ws = wb.create_sheet(CHECKS)
    setup_sheet(ws, CHECKS, [58, 20, 16, 44], landscape=False, tab=TEAL2)
    title_block(ws, "فحوصات صفرية — كل فرق يجب أن يكون 0.00",
                "لو ظهر فرق غير صفري فهناك حالة غير معروفة أو مبلغ في صف بلا معرف", 4)
    header_row(ws, 3, ["الفحص", "الفرق (ج.م)", "الحالة", "ماذا يعني؟"])
    ws.auto_filter.ref = None

    def status_sum(sheet, statuses):
        return "+".join(sumifs(sheet, "G", ("I", f'"{s}"')) for s in statuses)

    checks = [
        ("وارد: قائم + محصل + مرتجع + مظهر + ملغي − إجمالي الوارد",
         f"='{DASH}'!B4+" + sumifs(RECV, "G", ("I", '"محصل"')) + "+"
         + sumifs(RECV, "G", ("I", '"مرتجع"')) + "+"
         + sumifs(RECV, "G", ("I", '"مظهر للغير"')) + "+"
         + sumifs(RECV, "G", ("I", '"ملغي"')) + f"-'{DASH}'!B17",
         "كل شيك وارد في حالة واحدة فقط"),
        ("صادر: قائم + مصروف + مرتجع + ملغي − إجمالي الصادر",
         f"='{DASH}'!B5+" + sumifs(ISS, "G", ("I", '"مصروف"')) + "+"
         + sumifs(ISS, "G", ("I", '"مرتجع"')) + "+"
         + sumifs(ISS, "G", ("I", '"ملغي"')) + f"-'{DASH}'!B18",
         "كل شيك صادر في حالة واحدة فقط"),
        ("مجموع الوارد حسب الحالة − إجمالي الوارد",
         "=" + status_sum(RECV, RECV_STATUSES) + f"-'{DASH}'!B17",
         "لا حالة واردة خارج القائمة المعروفة"),
        ("مجموع الصادر حسب الحالة − إجمالي الصادر",
         "=" + status_sum(ISS, ISS_STATUSES) + f"-'{DASH}'!B18",
         "لا حالة صادرة خارج القائمة المعروفة"),
        ("قائم الوارد: اللوحة − عمود «مبلغ قائم»",
         f"='{DASH}'!B4-SUM('{RECV}'!$M${FIRST}:$M${LAST})",
         "مؤشر اللوحة يساوي مجموع السجل"),
        ("قائم الصادر: اللوحة − عمود «مبلغ قائم»",
         f"='{DASH}'!B5-SUM('{ISS}'!$M${FIRST}:$M${LAST})",
         "مؤشر اللوحة يساوي مجموع السجل"),
        ("صافي المركز − (قائم وارد − قائم صادر)",
         f"='{DASH}'!B6-('{DASH}'!B4-'{DASH}'!B5)",
         "تعريف صافي مركز الشيكات"),
        ("الاستحقاقات بالأسبوع وارد − قائم الوارد",
         f"='{CAL}'!B10-'{DASH}'!B4",
         "فترات التقويم تغطي كل القائم الوارد بلا فجوة"),
        ("الاستحقاقات بالأسبوع صادر − قائم الصادر",
         f"='{CAL}'!D10-'{DASH}'!B5",
         "فترات التقويم تغطي كل القائم الصادر بلا فجوة"),
        ("دفعات الايداع: مؤهل − دفعات − بلا دفعة",
         f"='{CUSTODY_SHEET}'!B9",
         "فحص دفعات الايداع في شيت الحيازة"),
        ("حيازة الوارد القائم − قائم الوارد في اللوحة",
         f"='{CUSTODY_SHEET}'!B4-'{DASH}'!B4",
         "كل وارد قائم له حيازة محسوبة"),
        ("اوراق الدفاتر: كل الاوراق − مستخدمة − ملغاة − متبقية",
         f"='{BOOKS_SHEET}'!G16",
         "فحص اوراق الدفاتر في شيت دفاتر وملغي وكشف وايقاف"),
        ("مطابقة كشف البنك: محصل ومصروف − مطابق − بفرق − غير مطابق",
         f"='{BOOKS_SHEET}'!G23",
         "فحص مطابقة سطر كشف البنك"),
        ("سجل الملغي: ملغي − مكتمل − ناقص",
         f"='{BOOKS_SHEET}'!G17-'{BOOKS_SHEET}'!G18-'{BOOKS_SHEET}'!H18",
         "كل ملغي اما مكتمل التوثيق او ناقص يراجع"),
        ("صفوف بمبلغ بلا معرف (وارد + صادر)",
         f"=COUNTIFS('{RECV}'!$A${FIRST}:$A${LAST},\"\",'{RECV}'!$G${FIRST}:$G${LAST},\">0\")"
         f"+COUNTIFS('{ISS}'!$A${FIRST}:$A${LAST},\"\",'{ISS}'!$G${FIRST}:$G${LAST},\">0\")",
         "كل مبلغ له شيك مسجل بمعرف"),
    ]
    for i, (label, formula, note) in enumerate(checks):
        r = 4 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, MONEY2, BOLD, CENTER)
        put(ws, r, 3, f'=IF(ABS(B{r})<0.01,"✓ صفر","⚠ راجع")', BLUE, None, BOLD, CENTER)
        put(ws, r, 4, note, font=SMALL)
    ws.conditional_formatting.add(f"C4:C{3 + len(checks)}",
        FormulaRule(formula=['ISNUMBER(SEARCH("راجع",C4))'],
                    fill=PatternFill("solid", fgColor="F4CCCC"),
                    font=Font(bold=True, color="9C0006")))
    ws.print_area = f"A1:D{3 + len(checks)}"

    # ------------------------------------------------- الرئيسية (اولا)
    ws = wb.create_sheet(HOME)
    setup_sheet(ws, HOME, [34, 22, 62], landscape=False, tab=GOLD)
    title_block(ws, "سجل الشيكات والشيكات الآجلة — الرئيسية",
                "روابط لكل الشيتات ومؤشرات مختصرة • بيانات SAMPLE خيالية فقط • الاصدار 5 — 02/01/2027",
                3, home=True)
    header_row(ws, 3, ["الشيت", "القيمة / الرابط", "ماذا فيه؟"])
    ws.auto_filter.ref = None
    home_links = [
        (SETTINGS, "تاريخ التقييم وحدود التنبيه والرصيد الافتتاحي وقوائم البنوك"),
        (RECV, "شيكات واردة: حالة وحيازة وسجل تسليم ودفعة ايداع وموعد متابعة"),
        (ISS, "شيكات صادرة: حالة وتاريخ بنكي متوقع وموعد متابعة"),
        (CAL, "قائم وارد وصادر مجمع بالاسبوع من تاريخ التقييم"),
        (DASH, "مؤشرات رئيسية بمعادلات من السجلين"),
        (V3, "حساب وسيط للمقاصة وتخصيص وسلاسل تظهير واستبدال"),
        (FORECAST, "حركة بنك متوقعة 90 يوما اسبوعيا وادنى رصيد متوقع"),
        (AGING, "اعمار المرتجعة ومغطى وغير مغطى ومواعيد المتابعة"),
        (CUSTODY_SHEET, "حيازة ودفعات ايداع لكل بنك وتاريخ وخطر كل طرف"),
        (BOOKS_SHEET, "دفاتر شيكات واوراقها وسجل ملغي ومطابقة كشف بنك وايقاف صرف"),
        (CHECKS, "فحوص صفرية كل فرق فيها لازم صفر"),
        (GUIDE, "شرح الاستخدام خطوة بخطوة (اخر شيت)"),
    ]
    for i, (sheet_name, desc) in enumerate(home_links):
        r = 4 + i
        put(ws, r, 1, sheet_name, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        link = put(ws, r, 2, f"افتح {sheet_name}", BLUE, None, BOLD, CENTER)
        link.hyperlink = Hyperlink(ref=link.coordinate,
                                   location=f"'{sheet_name}'!A1",
                                   display=f"افتح {sheet_name}")
        link.font = Font(name="Calibri", bold=True, color=TEAL2, size=11,
                         underline="single")
        put(ws, r, 3, desc, font=SMALL)
    home_kpis = [
        ("شيكات واردة قائمة", f"='{DASH}'!B4"),
        ("شيكات صادرة قائمة", f"='{DASH}'!B5"),
        ("صافي مركز الشيكات", f"='{DASH}'!B6"),
        ("اجمالي المرتجع", f"='{DASH}'!B12"),
        ("اجمالي دفعات الايداع", f"='{CUSTODY_SHEET}'!B7"),
        ("وارد قائم بلا مكان حفظ", f"='{CUSTODY_SHEET}'!B5"),
        ("اوراق دفاتر متبقية", f"='{BOOKS_SHEET}'!G14"),
        ("محصل ومصروف غير مطابق لكشف البنك", f"='{BOOKS_SHEET}'!G22"),
        ("تعليمات ايقاف صرف سارية", f"='{BOOKS_SHEET}'!G24"),
    ]
    base = 4 + len(home_links) + 1
    put(ws, base, 1, "مؤشرات مختصرة (معادلات)", ACCENT_FILL, font=WHITE_BOLD)
    for i, (label, formula) in enumerate(home_kpis):
        r = base + 1 + i
        put(ws, r, 1, label, LIGHT_FILL if i % 2 == 0 else None, font=BOLD)
        put(ws, r, 2, formula, BLUE, MONEY, BOLD, CENTER)
    ws.freeze_panes = "A4"
    ws.print_area = f"A1:C{base + len(home_kpis)}"
    wb.move_sheet(HOME, offset=-(len(wb.sheetnames) - 1))
    wb.move_sheet(GUIDE, offset=(len(wb.sheetnames) - 1))
    wb.active = wb[HOME]
    wb.properties.creator = "Ahmed Ezzat Ahmed"
    wb.properties.title = "Cheque Register & Post-Dated Cheque Control — SAMPLE"
    wb.properties.description = ("Arabic RTL cheque lifecycle register demo. "
                                 "Fictional SAMPLE data only.")
    wb.save(OUT)
    print(f"built {OUT.name}: {len(wb.sheetnames)} sheets {wb.sheetnames}")


if __name__ == "__main__":
    build()
