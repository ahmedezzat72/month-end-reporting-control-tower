#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the Arabic RTL Excel workbook for the Month-End Reporting Control
Tower (برج متابعة تقارير نهاية الشهر). Fictional SAMPLE data only.

v3 (2026-12-28). 11 sheets: الرئيسية / الإعدادات والقوائم /
مهام وتقويم الفروع / قيود وميزان المراجعة / تباينات وبنود وأدلة /
جداول التسوية / حزمة التقارير والقفل / بوابة الجاهزية / لوحة المؤشرات /
فحوصات صفرية / شرح واستخدام (اخيرا).
Yellow = input, blue = formula. No macros, no external links.
Run:  python3 build_workbook.py
"""
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation

SEED = {'period': 'ديسمبر 2026 (SAMPLE)', 'asOfDay': 1, 'thresholdPct': 15, 'materiality': 10000, 'tasks': [['T01', 'تجميع مبيعات وتحصيلات الفرع اليومية', 'فرع الشمال', 'محاسب الفرع', 'إيرادات', 0, 'مكتملة', 3, '', 'كشف مبيعات وتحصيلات'], ['T02', 'تجميع مبيعات وتحصيلات الفرع اليومية', 'فرع الجنوب', 'محاسب الفرع', 'إيرادات', 0, 'مكتملة', 3, '', 'كشف مبيعات وتحصيلات'], ['T03', 'تجميع مبيعات وتحصيلات الفرع اليومية', 'فرع الوسط', 'محاسب الفرع', 'إيرادات', 0, 'قيد التنفيذ', 3, 'تأخر كشف تحصيلات يوم أخير', 'كشف مبيعات وتحصيلات'], ['T04', 'مراجعة فروق النقدية اليومية ومتابعتها', 'فرع الشمال', 'محاسب الفرع', 'نقدية', 0, 'مكتملة', 2, '', 'محضر عدّ نقدية'], ['T05', 'مراجعة فروق النقدية اليومية ومتابعتها', 'فرع الجنوب', 'محاسب الفرع', 'نقدية', 0, 'محظورة', 2, 'فرق نقدية بلا تفسير مكتوب', 'محضر عدّ نقدية'], ['T06', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الشمال', 'محاسب + أمين مخزن', 'مخزون', 0, 'مكتملة', 3, '', 'كشوف جرد موقعة'], ['T07', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الجنوب', 'محاسب + أمين مخزن', 'مخزون', 1, 'قيد التنفيذ', 3, '', 'كشوف جرد موقعة'], ['T08', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الوسط', 'محاسب + أمين مخزن', 'مخزون', 1, 'لم تبدأ', 3, '', 'كشوف جرد موقعة'], ['T09', 'مراجعة عمولات منصات التوصيل والدفع', 'الإدارة المالية', 'محاسب التقارير', 'إيرادات', 2, 'قيد التنفيذ', 2, '', 'كشوف عمولات المنصات'], ['T10', 'تجميع السلف والخصومات الشهرية', 'الإدارة المالية', 'محاسب التقارير', 'أفراد', 1, 'مكتملة', 2, '', 'كشف سلف وخصومات'], ['T11', 'مراجعة حركة ميزان المراجعة والتفسيرات', 'الإدارة المالية', 'محاسب التقارير', 'مراجعة', 3, 'لم تبدأ', 3, '', 'ميزان مراجعة + تفسيرات'], ['T12', 'تجهيز قائمة أرباح وخسائر لكل فرع', 'الإدارة المالية', 'محاسب التقارير', 'تقارير', 4, 'لم تبدأ', 3, '', 'P&L لكل فرع'], ['T13', 'تفسير تباينات الأرباح والخسائر الكبيرة', 'الإدارة المالية', 'محاسب التقارير', 'مراجعة', 4, 'لم تبدأ', 2, '', 'مذكرة تفسير تباينات'], ['T14', 'متابعة البنود المعلقة والمستحقات والمقدمات', 'الإدارة المالية', 'محاسب التقارير', 'بنود مفتوحة', 2, 'قيد التنفيذ', 2, '', 'قائمة بنود مفتوحة'], ['T15', 'أرشفة مستندات وأدلة الشهر', 'الإدارة المالية', 'مساعد محاسب', 'أدلة', 5, 'لم تبدأ', 1, '', 'فهرس أدلة'], ['T16', 'مطابقة كشوف البنك الشهرية (متابعة فقط)', 'الإدارة المالية', 'محاسب الخزينة', 'بنوك', 2, 'محظورة', 2, 'كشف بنك فرع الجنوب لم يصل', 'كشوف بنك'], ['T17', 'مراجعة قيود التسوية قبل الترحيل', 'الإدارة المالية', 'محاسب التقارير', 'قيود', 3, 'قيد التنفيذ', 2, '', 'قائمة قيود مراجعة'], ['T18', 'إرسال حزمة تقارير الشهر للإدارة', 'الإدارة المالية', 'محاسب التقارير', 'تقارير', 5, 'لم تبدأ', 2, '', 'حزمة تقارير نهائية']], 'calendar': [['C01', 'فرع الشمال', 'تقرير مبيعات وتحصيلات الشهر', 0, 'تم التسليم', 0], ['C02', 'فرع الجنوب', 'تقرير مبيعات وتحصيلات الشهر', 0, 'تم التسليم', 1], ['C03', 'فرع الوسط', 'تقرير مبيعات وتحصيلات الشهر', 0, 'متأخر', None], ['C04', 'فرع الشمال', 'كشوف جرد نهاية الشهر', 1, 'تم التسليم', 1], ['C05', 'فرع الجنوب', 'كشوف جرد نهاية الشهر', 1, 'قيد الإعداد', None], ['C06', 'فرع الوسط', 'كشوف جرد نهاية الشهر', 1, 'لم يبدأ', None], ['C07', 'فرع الشمال', 'كشف سلف وخصومات الفرع', 1, 'تم التسليم', 0], ['C08', 'فرع الجنوب', 'كشف سلف وخصومات الفرع', 1, 'تم التسليم', 1], ['C09', 'فرع الوسط', 'كشف سلف وخصومات الفرع', 1, 'قيد الإعداد', None]], 'journals': [['J01', 'JV-1201', 'تسوية مصروفات مستحقة — مرافق', 'الإدارة المالية', 18500, 18500, 'مُرحّلة', 'مساعد محاسب', 'محاسب التقارير', 2], ['J02', 'JV-1202', 'إطفاء جزء من مصروفات مقدمة', 'الإدارة المالية', 9200, 9200, 'تمت مراجعتها', 'مساعد محاسب', 'محاسب التقارير', 2], ['J03', 'JV-1203', 'تسوية عمولات منصات توصيل', 'فرع الشمال', 14750, 14750, 'مُرحّلة', 'محاسب الفرع', 'محاسب التقارير', 1], ['J04', 'JV-1204', 'تسوية فروق جرد مخزون', 'فرع الشمال', 6300, 6300, 'تمت مراجعتها', 'محاسب الفرع', 'محاسب التقارير', 3], ['J05', 'JV-1205', 'مستحقات صيانة دورية', 'فرع الجنوب', 11200, 11200, 'مسودة', 'محاسب الفرع', '', 3], ['J06', 'JV-1206', 'تسوية سلف موظفين على الرواتب', 'الإدارة المالية', 27800, 27800, 'مُرحّلة', 'محاسب التقارير', 'مدير مالي', 1], ['J07', 'JV-1207', 'إيرادات مستحقة — خدمات', 'فرع الوسط', 8400, 8400, 'مسودة', 'محاسب الفرع', '', 3], ['J08', 'JV-1208', 'تسوية تأمين مقدم', 'الإدارة المالية', 4500, 4500, 'تمت مراجعتها', 'مساعد محاسب', 'محاسب التقارير', 2], ['J09', 'JV-1209', 'مخصص مصروفات تشغيل', 'فرع الجنوب', 15900, 15900, 'مسودة', 'محاسب الفرع', '', 4], ['J10', 'JV-1210', 'تسوية تحصيلات بطاقات معلقة', 'فرع الوسط', 22100, 21900, 'مسودة', 'محاسب الفرع', '', 2]], 'tb': [['نقدية بالخزينة', 'مجمع الفروع', 96400, 88250, 'سداد موردين آخر الشهر'], ['بنوك — حسابات جارية', 'مجمع الفروع', 412300, 468900, ''], ['عملاء ومنصات توصيل', 'مجمع الفروع', 58700, 91300, ''], ['مخزون مواد وخامات', 'مجمع الفروع', 143800, 128400, 'استهلاك موسمي أعلى'], ['مصروفات مقدمة', 'مجمع الفروع', 27600, 18400, 'إطفاء شهري منتظم'], ['موردون', 'مجمع الفروع', 176500, 231800, ''], ['مصروفات مستحقة', 'مجمع الفروع', 32100, 48900, 'مرافق وصيانة مستحقة'], ['سلف موظفين', 'مجمع الفروع', 19800, 12400, 'خصم سلف من رواتب الشهر'], ['إيرادات مبيعات', 'مجمع الفروع', 842000, 918500, 'نمو مبيعات فرع الشمال'], ['تكلفة مواد مستهلكة', 'مجمع الفروع', 286400, 341900, ''], ['مصروفات تشغيل', 'مجمع الفروع', 198700, 207300, ''], ['عمولات منصات وبنوك', 'مجمع الفروع', 31200, 39850, '']], 'pnl': [['إيرادات المبيعات', 'فرع الشمال', 340000, 371200, 'محاسب التقارير', 'حملة موسمية ناجحة', 'تم التفسير'], ['إيرادات المبيعات', 'فرع الجنوب', 295000, 281400, 'محاسب التقارير', '', 'بانتظار التفسير'], ['إيرادات المبيعات', 'فرع الوسط', 260000, 265900, 'محاسب التقارير', 'ضمن النطاق المقبول', 'تم التفسير'], ['تكلفة المواد', 'فرع الشمال', 108800, 126500, 'محاسب الفرع', '', 'بانتظار التفسير'], ['تكلفة المواد', 'فرع الجنوب', 94400, 101200, 'محاسب الفرع', 'ارتفاع أسعار خامات', 'تم التفسير'], ['تكلفة المواد', 'فرع الوسط', 83200, 114200, 'محاسب الفرع', '', 'بانتظار التفسير'], ['مصروفات تشغيل', 'مجمع الفروع', 195000, 207300, 'محاسب التقارير', 'صيانة طارئة', 'تم التفسير'], ['عمولات منصات وبنوك', 'مجمع الفروع', 32000, 39850, 'محاسب التقارير', '', 'بانتظار التفسير']], 'openItems': [['O01', 'مستحق', 'فاتورة مرافق مستحقة لم تصل بعد', 'فرع الجنوب', 7400, 'محاسب الفرع', 2, 'مفتوح', 6], ['O02', 'مستحق', 'مستحقات صيانة دورية', 'فرع الجنوب', 11200, 'محاسب الفرع', 3, 'مفتوح', 12], ['O03', 'مقدم', 'تأمين مقدم يُطفأ شهريًا', 'الإدارة المالية', 13500, 'مساعد محاسب', 2, 'قيد المتابعة', 45], ['O04', 'مقدم', 'إيجار مقدم — ربع سنوي', 'فرع الشمال', 36000, 'محاسب التقارير', 2, 'قيد المتابعة', 30], ['O05', 'معلّق', 'تحصيلات بطاقات معلقة بالبنك', 'فرع الوسط', 22100, 'محاسب الخزينة', 1, 'مفتوح', 4], ['O06', 'معلّق', 'فرق نقدية قيد التحقق', 'فرع الجنوب', 1350, 'محاسب الفرع', 0, 'مفتوح', 2], ['O07', 'مستحق', 'عمولات منصات مستحقة', 'الإدارة المالية', 9800, 'محاسب التقارير', 2, 'قيد المتابعة', 8], ['O08', 'معلّق', 'شيك مورد لم يُصرف بعد', 'الإدارة المالية', 15400, 'محاسب الخزينة', 4, 'قيد المتابعة', 15]], 'evidence': [['E01', 'كشف مبيعات وتحصيلات — فرع الشمال', 'فرع الشمال', 'مستلم', 'محاسب الفرع', 'T01'], ['E02', 'كشف مبيعات وتحصيلات — فرع الجنوب', 'فرع الجنوب', 'مستلم', 'محاسب الفرع', 'T02'], ['E03', 'كشف مبيعات وتحصيلات — فرع الوسط', 'فرع الوسط', 'ناقص', 'محاسب الفرع', 'T03'], ['E04', 'محاضر عدّ نقدية الفروع', 'مجمع الفروع', 'قيد المراجعة', 'محاسب الخزينة', 'T04'], ['E05', 'كشوف جرد موقعة — فرع الشمال', 'فرع الشمال', 'مستلم', 'أمين مخزن', 'T06'], ['E06', 'كشوف جرد موقعة — فرع الجنوب', 'فرع الجنوب', 'قيد المراجعة', 'أمين مخزن', 'T07'], ['E07', 'كشوف جرد موقعة — فرع الوسط', 'فرع الوسط', 'ناقص', 'أمين مخزن', 'T08'], ['E08', 'كشوف عمولات المنصات', 'الإدارة المالية', 'قيد المراجعة', 'محاسب التقارير', 'T09'], ['E09', 'كشف سلف وخصومات الشهر', 'الإدارة المالية', 'مستلم', 'محاسب التقارير', 'T10'], ['E10', 'كشوف بنك الشهر', 'الإدارة المالية', 'ناقص', 'محاسب الخزينة', 'T16']]}

TASK_EXTRA = {
    "T03": ["", "طلب كشف اليوم الاخير من الفرع", ""],
    "T05": ["", "طلب تفسير مكتوب من امين الخزينة", "تصعيد لمدير الفرع اذا لم يصل التفسير اليوم"],
    "T07": ["", "اكمال عد الاصناف المتبقية", ""],
    "T09": ["", "مطابقة كشوف المنصات مع التحصيلات", ""],
    "T11": ["T03", "", ""], "T12": ["T11", "", ""], "T13": ["T12", "", ""],
    "T14": ["", "مراجعة البنود الاقدم اولا", ""],
    "T15": ["T14", "", ""],
    "T16": ["", "طلب كشف البنك من البنك والفرع", "تصعيد لمحاسب الخزينة والبنك"],
    "T17": ["T09", "مراجعة قيود التسوية المسودة", ""], "T18": ["T13", "", ""],
}
SCHEDULES_SEED = [
    ["S01", "مستحق", "مرافق مستحقة", "فرع الجنوب", "محاسب الفرع", 32100, 18500, 16800, 16800, "تم الاعتراف", 2],
    ["S02", "مقدم", "تأمين مقدم", "الإدارة المالية", "مساعد محاسب", 18400, 0, 4600, 4600, "تم الاعتراف", 2],
    ["S03", "مقدم", "إيجار مقدم فرع الشمال", "فرع الشمال", "محاسب التقارير", 36000, 0, 12000, 12000, "تم الاعتراف", 2],
    ["S04", "اهلاك", "اهلاك معدات مطبخ", "مجمع الفروع", "محاسب التقارير", 148500, 0, 8250, 8250, "تم الاعتراف", 3],
    ["S05", "مستحق", "صيانة دورية مستحقة", "فرع الجنوب", "محاسب الفرع", 11200, 5600, 5600, 0, "لم يبدأ", 3],
    ["S06", "اهلاك", "اهلاك اثاث وتجهيزات", "مجمع الفروع", "مساعد محاسب", 67200, 0, 4200, 0, "قيد التنفيذ", 3],
]
SCHED = (4, 23)
TB_EXTRA = {0: [8000, "توقيت", "كشف سداد موردين"], 3: [12000, "متكرر", "كشوف جرد"],
    4: [9200, "متكرر", "جدول مقدمات"], 6: [15000, "توقيت", "فواتير مرافق وصيانة"],
    7: [7000, "متكرر", "كشف سلف"], 8: [60000, "مرة واحدة", "تقرير مبيعات فرع الشمال"]}
PNL_EXTRA = {0: [28000, "مرة واحدة", "تقرير حملة موسمية"], 2: [5900, "متكرر", "تقرير مبيعات"],
    4: [5000, "متكرر", "فواتير خامات"], 6: [11000, "مرة واحدة", "فاتورة صيانة طارئة"]}
OPEN_EXTRA = {"O01": ["يحل هذا الشهر", ""], "O02": ["يحل هذا الشهر", ""],
    "O03": ["مرحل للشهر التالي", "تامين سنوي يطفا شهريا ويبقى بعمره الاصلي"],
    "O04": ["مرحل للشهر التالي", "ايجار ربع سنوي يطفا شهريا"],
    "O05": ["يحل هذا الشهر", ""], "O06": ["يحل هذا الشهر", ""],
    "O07": ["يحل هذا الشهر", ""], "O08": ["غير محدد", ""]}
SCHED_EXTRA = {"S01": ["عالية", "معتمد", "محاسب التقارير"],
    "S02": ["منخفضة", "معتمد", "محاسب التقارير"],
    "S03": ["متوسطة", "معتمد مع بنود مرحلة", "مدير مالي"],
    "S04": ["متوسطة", "معتمد", "مدير مالي"],
    "S05": ["عالية", "غير معتمد", ""], "S06": ["متوسطة", "غير معتمد", ""]}
CRITICAL = {"T03", "T11", "T12", "T13", "T18"}

OUT = Path(__file__).resolve().parent / "month-end-reporting-control-tower.xlsx"

INDIGO = "23235C"
GOLD = "C9A227"
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # inputs
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formulas
HEAD_FILL = PatternFill("solid", fgColor=INDIGO)
TITLE_FILL = PatternFill("solid", fgColor=GOLD)
HEAD_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, color=INDIGO, size=14)
BOLD = Font(bold=True, size=11)
THIN = Border(*[Side(style="thin", color="DCD9F2")] * 4)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)
NUM = '#,##0'
PCT = '0.0%'

SET = "'الإعدادات والقوائم'"
ASOF = f"{SET}!$B$4"
THR = f"{SET}!$B$5"
MAT = f"{SET}!$B$6"

# section row ranges (capacity includes spare rows for monthly rollover)
TASKS = (4, 43)      # مهام
CAL = (48, 67)       # تقويم الفروع
JRN = (4, 28)        # قيود
TB = (33, 62)        # ميزان مراجعة
PNL = (4, 28)        # تباينات
OPEN = (33, 57)      # بنود مفتوحة
EV = (62, 86)        # أدلة

S_TASKS = "'مهام وتقويم الفروع'"
S_JRN = "'قيود وميزان المراجعة'"
S_PNL = "'تباينات وبنود وأدلة'"


def style_sheet(ws, title, widths, landscape=True):
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:3"
    ws.oddHeader.center.text = title + " (SAMPLE)"
    ws.oddFooter.center.text = "صفحة &P من &N — بيانات SAMPLE خيالية"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title_row(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="right", vertical="center")
    ws.row_dimensions[row].height = 26


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = HEAD_FONT
        c.fill = HEAD_FILL
        c.alignment = CENTER
        c.border = THIN
    ws.row_dimensions[row].height = 30


def put(ws, row, col, value, fill, fmt=None, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.fill = fill
    c.border = THIN
    c.alignment = align
    if fmt:
        c.number_format = fmt
    return c


def add_validation(ws, formula, rng, prompt):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showDropDown=False, promptTitle="اختر", prompt=prompt)
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def build():
    wb = Workbook()

    # ---------------------------------------------------------- 1) الرئيسية
    ws = wb.active
    ws.title = "الرئيسية"
    style_sheet(ws, "الرئيسية", [34, 80, 22], landscape=False)
    title_row(ws, 1, "برج متابعة تقارير نهاية الشهر v3 — الرئيسية (SAMPLE خيالية)", 3)
    put(ws, 2, 1, "جاهزية التقارير", BLUE).font = BOLD
    put(ws, 2, 2, f"=IF(SUM('مهام وتقويم الفروع'!H{TASKS[0]}:H{TASKS[1]})=0,0,SUM('مهام وتقويم الفروع'!L{TASKS[0]}:L{TASKS[1]})/SUM('مهام وتقويم الفروع'!H{TASKS[0]}:H{TASKS[1]}))", BLUE, fmt=PCT, align=CENTER).font = BOLD
    put(ws, 2, 3, "بوابة الجاهزية في ورقتها", BLUE, align=CENTER)
    nav = [
        ("الإعدادات والقوائم", "الفترة واليوم المرجعي وحدا التنبيه والاهمية"),
        ("مهام وتقويم الفروع", "مهام باعتماد وحرج وتأخر واكتمال ادلة، وتقويم فروع"),
        ("قيود وميزان المراجعة", "جاهزية قيود وحركة ميزان وجودة تفسير"),
        ("تباينات وبنود وأدلة", "تباينات وبنود مفتوحة بعمر وترحيل وادلة"),
        ("جداول التسوية", "مستحقات ومقدمات واهلاك ومخاطرة واعتماد"),
        ("حزمة التقارير والقفل", "درجة الحزمة وقفل الشهر وسجل التدقيق"),
        ("بوابة الجاهزية", "قرار تمر/محظورة وعوائق محسوبة"),
        ("لوحة المؤشرات", "كل المؤشرات في مكان واحد"),
        ("فحوصات صفرية", "فحوص يجب ان تكون صفرا"),
        ("شرح واستخدام", "الدليل الكامل في اخر ورقة"),
    ]
    r = 4
    for name, desc in nav:
        c = put(ws, r, 1, name, BLUE)
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{name}'!A1")
        c.font = Font(bold=True, color="0563C1", underline="single")
        put(ws, r, 2, desc, PatternFill("solid", fgColor="FFFFFF"))
        put(ws, r, 3, "افتح", BLUE, align=CENTER)
        ws.row_dimensions[r].height = 30
        r += 1
    put(ws, r + 1, 1, "بداية شهر جديد", BLUE).font = BOLD
    put(ws, r + 1, 2, "انسخ الملف وامسح الاصفر فقط واترك الازرق، وحدث الاعدادات. بيانات SAMPLE خيالية.", PatternFill("solid", fgColor="FFFFFF"))
    lines = [
        ("الهدف", "متابعة وتنسيق ومراجعة تقارير نهاية الشهر: مهام بمسؤول وموعد وحالة وعائق، تقويم تقارير الفروع، جاهزية القيود (حالة فقط)، حركة ميزان المراجعة، تباينات الأرباح والخسائر، البنود المفتوحة، والأدلة."),
        ("نطاق صادق", "أداة متابعة تقارير وتعلم. لا تدّعي ملكية إقفال الشهر بالكامل، ولا يوجد محرك ترحيل قيود، وليست بديلًا عن مراجعة محاسب مختص لبيانات حقيقية."),
        ("البيانات", "كل الأسماء والأرقام SAMPLE خيالية للعرض والتعلم. لا تُدخل بيانات شركة حقيقية في نسخة عامة."),
        ("الألوان", "الأصفر = إدخال يدوي، الأزرق = معادلات لا تُكتب فوقها."),
        ("بداية شهر جديد", "انسخ الملف، امسح الصفوف الصفراء فقط (اترك المعادلات الزرقاء)، حدّث الفترة واليوم المرجعي في ورقة الإعدادات، وابدأ من جديد. توجد صفوف احتياطية جاهزة بالمعادلات في كل قسم."),
        ("اليوم المرجعي", "0 = آخر يوم في الشهر، +1 = أول يوم عمل بعده، والأرقام السالبة قبل نهاية الشهر. المهمة متأخرة إذا كان يوم استحقاقها قبل اليوم المرجعي ولم تكتمل."),
        ("حد التنبيه", "تُعلَّم حركة ميزان المراجعة أو تباين الأرباح والخسائر إذا بلغت النسبة حد التنبيه وبلغ المبلغ حد الأهمية معًا، ويُطلب تفسير مكتوب."),
        ("الجاهزية", "نسبة الجاهزية مرجحة بأوزان المهام: مجموع أوزان المكتملة ÷ مجموع الأوزان."),
        ("الفحوص", "ورقة «فحوصات صفرية» يجب أن تكون كلها صفرًا (عدا عدّاد القيود غير المتوازنة الذي يجب تصحيحه قبل أي ترحيل)."),
        ("الاصدار v3", "v3 2026-12-28: جداول مستحقات ومقدمات واهلاك برصيد ختامي = افتتاحي + اضافات − معترف به، درجة جاهزية حزمة التقارير بمكونات واوزان معلنة وقائمة عوائق، قفل شهر وفتح بسبب موثق وسجل تدقيق، واعمدة اعتماد وخطوة تالية وتصعيد للمهام وسير تفسير بمسؤول وموعد وحالة."),
        ("قفل الشهر", "في ورقة حزمة التقارير والقفل: اكتب نعم عند قفل الشهر ولا تعدل الصفوف الصفراء بعده، وفتح القفل يحتاج سببا مكتوبا في سجل التدقيق بنفس الورقة."),
        ("بوابة v3", "بوابة الجاهزية قرار ثنائي تمر/محظورة غير درجة الحزمة. المسار الحرج اطول سلسلة اعتماديات (في الويب محسوب، وفي Excel علم على مهام السلسلة بنعم). جودة التفسير تحتاج سببا ومبلغ محرك يغطي 80% من الحركة وطبيعة ومرجع دليل. اعتماد الجدول بمعتمد غير المسؤول، والبند المرحل يحتاج سببا ويبقى بعمره الاصلي."),
        ("المؤلف", "Ahmed Ezzat Ahmed — https://ahmedezzat72.github.io/ — https://github.com/ahmedezzat72"),
    ]

    # ---------------------------------------------------------- 2) إعدادات
    ws = wb.create_sheet("الإعدادات والقوائم")
    style_sheet(ws, "الإعدادات والقوائم", [34, 22, 4, 30, 30], landscape=False)
    title_row(ws, 1, "الإعدادات والقوائم (SAMPLE)", 5)
    settings = [
        (3, "الفترة", SEED["period"], None),
        (4, "اليوم المرجعي (0 = آخر يوم بالشهر)", SEED["asOfDay"], '0'),
        (5, "حد التنبيه للحركة %", SEED["thresholdPct"], '0'),
        (6, "حد الأهمية (جنيه)", SEED["materiality"], NUM),
        (7, "الشهر (YYYY-MM)", "2026-12", None),
        (10, "الاصدار", "v3 2026-12-28", None),
    ]
    for row, label, value, fmt in settings:
        put(ws, row, 1, label, BLUE).font = BOLD
        put(ws, row, 2, value, YELLOW, fmt=fmt, align=CENTER)
    put(ws, 8, 1, "ملحوظة: تغيير اليوم المرجعي أو الحدين يحدّث كل التنبيهات والمؤشرات فورًا.", BLUE)
    ws.merge_cells("A8:B8")
    lists = {
        "D": ("حالات المهام", ["لم تبدأ", "قيد التنفيذ", "مكتملة", "محظورة"]),
        "E": ("حالات القيود", ["مسودة", "تمت مراجعتها", "مُرحّلة"]),
    }
    for col, (label, values) in lists.items():
        c = ws[f"{col}2"]
        c.value = label
        c.font = HEAD_FONT
        c.fill = HEAD_FILL
        c.alignment = CENTER
        for i, v in enumerate(values):
            put(ws, 3 + i, 4 if col == "D" else 5, v, YELLOW, align=CENTER)

    # ---------------------------------------------------------- 3) مهام وتقويم
    ws = wb.create_sheet("مهام وتقويم الفروع")
    style_sheet(ws, "مهام وتقويم الفروع", [9, 38, 15, 17, 13, 12, 13, 9, 26, 24, 11, 12, 13, 28, 28, 10, 13, 11, 13, 13])
    title_row(ws, 1, "قائمة مهام تقارير نهاية الشهر (SAMPLE) — أصفر إدخال / أزرق معادلات", 20)
    put(ws, 2, 1, "اليوم المرجعي:", BLUE).font = BOLD
    put(ws, 2, 2, f"={ASOF}", BLUE, fmt='0', align=CENTER)
    header_row(ws, 3, ["الكود", "المهمة", "الفرع", "المسؤول", "التصنيف", "يوم الاستحقاق",
                       "الحالة", "الوزن", "العائق", "الدليل المطلوب", "متأخرة؟", "وزن مكتمل",
                       "تعتمد على", "الخطوة التالية", "مسار التصعيد", "حرجة؟",
                       "مهام تعتمد عليها", "ايام تأخر", "ادلة مستلمة", "ادلة مرتبطة"])
    for i in range(TASKS[0], TASKS[1] + 1):
        seed = SEED["tasks"][i - TASKS[0]] if i - TASKS[0] < len(SEED["tasks"]) else [None] * 10
        for col, val in enumerate(seed, 1):
            fmt = '0' if col in (6, 8) else None
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 6, 7, 8) else RIGHT)
        put(ws, i, 11, f'=IF($A{i}="","",IF(AND($F{i}<{ASOF},$G{i}<>"مكتملة"),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 12, f'=IF($A{i}="","",IF($G{i}="مكتملة",$H{i},0))',
            BLUE, fmt='0', align=CENTER)
        extra = TASK_EXTRA.get(seed[0], ["", "", ""]) if seed[0] else ["", "", ""]
        for col, val in enumerate(extra, 13):
            put(ws, i, col, val or None, YELLOW, align=CENTER if col == 13 else RIGHT)
        put(ws, i, 16, ("نعم" if seed[0] in CRITICAL else "لا") if seed[0] else None,
            YELLOW, align=CENTER)
        put(ws, i, 17, f'=IF($A{i}="","",COUNTIF($M${TASKS[0]}:$M${TASKS[1]},$A{i}))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 18, f'=IF($A{i}="","",IF($G{i}="مكتملة",0,MAX(0,{ASOF}-$F{i})))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 19, f'=IF($A{i}="","",COUNTIFS({S_PNL}!$F${EV[0]}:$F${EV[1]},$A{i},{S_PNL}!$D${EV[0]}:$D${EV[1]},"مستلم"))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 20, f'=IF($A{i}="","",COUNTIF({S_PNL}!$F${EV[0]}:$F${EV[1]},$A{i}))',
            BLUE, fmt='0', align=CENTER)
    tr = TASKS[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 8, f"=SUM(H{TASKS[0]}:H{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 11, f"=SUM(K{TASKS[0]}:K{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 12, f"=SUM(L{TASKS[0]}:L{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:T{TASKS[1]}"
    add_validation(ws, f"{SET}!$D$3:$D$6", f"G{TASKS[0]}:G{TASKS[1]}", "حالة المهمة")
    add_validation(ws, '"فرع الشمال,فرع الجنوب,فرع الوسط,الإدارة المالية,مجمع الفروع"',
                   f"C{TASKS[0]}:C{TASKS[1]}", "الفرع")
    add_validation(ws, '"نعم,لا"', f"P{TASKS[0]}:P{TASKS[1]}", "مهمة على المسار الحرج")

    cr = CAL[0] - 2
    title_row(ws, cr, "تقويم تقارير الفروع (SAMPLE)", 15)
    header_row(ws, cr + 1, ["الكود", "الفرع", "التقرير", "يوم الاستحقاق", "الحالة",
                            "يوم التسليم", "في الموعد؟ (1/0)", "", "", "", "", "", "", "", ""])
    for i in range(CAL[0], CAL[1] + 1):
        seed = SEED["calendar"][i - CAL[0]] if i - CAL[0] < len(SEED["calendar"]) else [None] * 6
        for col, val in enumerate(seed, 1):
            fmt = '0' if col in (4, 6) else None
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 4, 5, 6) else RIGHT)
        put(ws, i, 7,
            f'=IF($A{i}="","",IF(AND($E{i}="تم التسليم",$F{i}<>"",$F{i}<=$D{i}),1,0))',
            BLUE, fmt='0', align=CENTER)
    tr = CAL[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 7, f"=SUM(G{CAL[0]}:G{CAL[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"لم يبدأ,قيد الإعداد,تم التسليم,متأخر"',
                   f"E{CAL[0]}:E{CAL[1]}", "حالة التقرير")

    # ---------------------------------------------------------- 4) قيود وميزان
    ws = wb.create_sheet("قيود وميزان المراجعة")
    style_sheet(ws, "قيود وميزان المراجعة", [9, 11, 34, 15, 13, 13, 11, 12, 14, 15, 15, 12, 14, 13, 24, 14])
    title_row(ws, 1, "قائمة جاهزية القيود — حالة فقط، لا محرك ترحيل (SAMPLE)", 12)
    header_row(ws, 3, ["الكود", "المرجع", "البيان", "الفرع", "مدين", "دائن", "الفرق",
                       "متوازن؟ (1/0)", "الحالة", "المُعدّ", "المُراجِع", "يوم الاستحقاق"])
    for i in range(JRN[0], JRN[1] + 1):
        seed = SEED["journals"][i - JRN[0]] if i - JRN[0] < len(SEED["journals"]) else [None] * 10
        vals = [seed[0], seed[1], seed[2], seed[3], seed[4], seed[5],
                None, None, seed[6], seed[7], seed[8], seed[9]]
        for col, val in enumerate(vals, 1):
            if col in (7, 8):
                continue
            fmt = NUM if col in (5, 6) else ('0' if col == 12 else None)
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 2, 9, 12) else RIGHT)
        put(ws, i, 7, f'=IF($A{i}="","",$E{i}-$F{i})', BLUE, fmt=NUM, align=CENTER)
        put(ws, i, 8, f'=IF($A{i}="","",IF(ABS($G{i})<=0.005,1,0))', BLUE, fmt='0', align=CENTER)
    tr = JRN[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 5, f"=SUM(E{JRN[0]}:E{JRN[1]})", BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 6, f"=SUM(F{JRN[0]}:F{JRN[1]})", BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 8, f"=SUM(H{JRN[0]}:H{JRN[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:L{JRN[1]}"
    add_validation(ws, f"{SET}!$E$3:$E$5", f"I{JRN[0]}:I{JRN[1]}", "حالة القيد")

    cr = TB[0] - 2
    title_row(ws, cr, "مراجعة حركة ميزان المراجعة — تنبيه وتفسير مطلوب (SAMPLE)", 12)
    header_row(ws, cr + 1, ["الحساب", "النطاق", "الشهر السابق", "الشهر الحالي", "التغير",
                            "التغير %", "مُعلَّم؟ (1/0)", "تفسير مطلوب؟ (1/0)", "التفسير",
                            "مسؤول التفسير", "موعد التفسير", "حالة التفسير",
                            "مبلغ المحرك", "طبيعة الحركة", "مرجع الدليل", "جودة التفسير"])
    for i in range(TB[0], TB[1] + 1):
        seed = SEED["tb"][i - TB[0]] if i - TB[0] < len(SEED["tb"]) else [None] * 5
        put(ws, i, 1, seed[0], YELLOW)
        put(ws, i, 2, seed[1], YELLOW, align=CENTER)
        put(ws, i, 3, seed[2], YELLOW, fmt=NUM)
        put(ws, i, 4, seed[3], YELLOW, fmt=NUM)
        put(ws, i, 5, f'=IF($A{i}="","",$D{i}-$C{i})', BLUE, fmt=NUM)
        put(ws, i, 6, f'=IF($A{i}="","",IF($C{i}=0,IF($D{i}=0,0,1),$E{i}/ABS($C{i})))',
            BLUE, fmt=PCT, align=CENTER)
        put(ws, i, 7,
            f'=IF($A{i}="","",IF(AND(ABS($F{i})>={THR}/100,ABS($E{i})>={MAT}),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 8, f'=IF($A{i}="","",IF(AND($G{i}=1,$I{i}=""),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 9, seed[4], YELLOW)
        if seed[0]:
            put(ws, i, 10, "محاسب التقارير", YELLOW)
            put(ws, i, 11, 3, YELLOW, fmt='0', align=CENTER)
            put(ws, i, 12, "تم التفسير" if seed[4] else "بانتظار التفسير", YELLOW, align=CENTER)
        extra = TB_EXTRA.get(i - TB[0], ["", "غير مصنف", ""]) if seed[0] else ["", "", ""]
        put(ws, i, 13, extra[0] or None, YELLOW, fmt=NUM, align=CENTER)
        put(ws, i, 14, extra[1] or None, YELLOW, align=CENTER)
        put(ws, i, 15, extra[2] or None, YELLOW)
        put(ws, i, 16, f'=IF($A{i}="","",IF($G{i}=0,"غير مطلوب",IF($I{i}="","مفقود",IF(AND($M{i}>=ABS($E{i})*0.8,$N{i}<>"غير مصنف",$N{i}<>"",$O{i}<>""),"كامل",IF(OR($M{i}>=ABS($E{i})*0.8,$N{i}<>"غير مصنف",$O{i}<>""),"جزئي","ضعيف")))))',
            BLUE, align=CENTER)
    tr = TB[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 7, f"=SUM(G{TB[0]}:G{TB[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 8, f"=SUM(H{TB[0]}:H{TB[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"غير مصنف,متكرر,مرة واحدة,توقيت"', f"N{TB[0]}:N{TB[1]}", "طبيعة الحركة")

    # ---------------------------------------------------------- 5) تباينات وبنود وأدلة
    ws = wb.create_sheet("تباينات وبنود وأدلة")
    style_sheet(ws, "تباينات وبنود وأدلة", [24, 15, 14, 14, 13, 11, 16, 28, 14, 13, 13, 14, 13, 24, 14])
    title_row(ws, 1, "متابعة تفسير تباينات الأرباح والخسائر (SAMPLE)", 15)
    header_row(ws, 3, ["البند", "الفرع", "الموازنة", "الفعلي", "التباين", "التباين %",
                       "المسؤول عن التفسير", "التفسير", "الحالة", "تفسير مطلوب؟ (1/0)", "موعد التفسير",
                       "مبلغ المحرك", "طبيعة الحركة", "مرجع الدليل", "جودة التفسير"])
    for i in range(PNL[0], PNL[1] + 1):
        seed = SEED["pnl"][i - PNL[0]] if i - PNL[0] < len(SEED["pnl"]) else [None] * 7
        put(ws, i, 1, seed[0], YELLOW)
        put(ws, i, 2, seed[1], YELLOW, align=CENTER)
        put(ws, i, 3, seed[2], YELLOW, fmt=NUM)
        put(ws, i, 4, seed[3], YELLOW, fmt=NUM)
        put(ws, i, 5, f'=IF($A{i}="","",$D{i}-$C{i})', BLUE, fmt=NUM)
        put(ws, i, 6, f'=IF($A{i}="","",IF($C{i}=0,IF($D{i}=0,0,1),$E{i}/ABS($C{i})))',
            BLUE, fmt=PCT, align=CENTER)
        put(ws, i, 7, seed[4], YELLOW)
        put(ws, i, 8, seed[5], YELLOW)
        put(ws, i, 9, seed[6], YELLOW, align=CENTER)
        put(ws, i, 10,
            f'=IF($A{i}="","",IF(AND(ABS($F{i})>={THR}/100,ABS($E{i})>={MAT},$H{i}=""),1,0))',
            BLUE, fmt='0', align=CENTER)
        if seed[0]:
            put(ws, i, 11, 4, YELLOW, fmt='0', align=CENTER)
        extra = PNL_EXTRA.get(i - PNL[0], ["", "غير مصنف", ""]) if seed[0] else ["", "", ""]
        put(ws, i, 12, extra[0] or None, YELLOW, fmt=NUM, align=CENTER)
        put(ws, i, 13, extra[1] or None, YELLOW, align=CENTER)
        put(ws, i, 14, extra[2] or None, YELLOW)
        put(ws, i, 15, f'=IF($A{i}="","",IF(OR(ABS($F{i})<{THR}/100,ABS($E{i})<{MAT}),"غير مطلوب",IF($H{i}="","مفقود",IF(AND($L{i}>=ABS($E{i})*0.8,$M{i}<>"غير مصنف",$M{i}<>"",$N{i}<>""),"كامل",IF(OR($L{i}>=ABS($E{i})*0.8,$M{i}<>"غير مصنف",$N{i}<>""),"جزئي","ضعيف")))))',
            BLUE, align=CENTER)
    tr = PNL[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 10, f"=SUM(J{PNL[0]}:J{PNL[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:O{PNL[1]}"
    add_validation(ws, '"بانتظار التفسير,قيد الكتابة,تم التفسير,تمت مراجعة التفسير"', f"I{PNL[0]}:I{PNL[1]}", "حالة التفسير")
    add_validation(ws, '"غير مصنف,متكرر,مرة واحدة,توقيت"', f"M{PNL[0]}:M{PNL[1]}", "طبيعة الحركة")

    cr = OPEN[0] - 2
    title_row(ws, cr, "البنود المفتوحة: مستحقات ومقدمات ومعلّقات (SAMPLE)", 10)
    header_row(ws, cr + 1, ["الكود", "النوع", "البيان", "الفرع", "المبلغ", "المسؤول",
                            "يوم الاستحقاق", "الحالة", "العمر (يوم)", "متأخر؟ (1/0)",
                            "فئة العمر", "مستوى التصعيد", "قرار الترحيل", "سبب الترحيل"])
    for i in range(OPEN[0], OPEN[1] + 1):
        seed = SEED["openItems"][i - OPEN[0]] if i - OPEN[0] < len(SEED["openItems"]) else [None] * 9
        for col, val in enumerate(seed, 1):
            fmt = NUM if col == 5 else ('0' if col in (7, 9) else None)
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 2, 7, 8, 9) else RIGHT)
        put(ws, i, 10,
            f'=IF($A{i}="","",IF(AND($G{i}<{ASOF},$H{i}<>"مغلق"),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 11, f'=IF($A{i}="","",IF($I{i}<=30,"0-30",IF($I{i}<=60,"31-60",IF($I{i}<=90,"61-90","فوق 90"))))',
            BLUE, align=CENTER)
        put(ws, i, 12, f'=IF($A{i}="","",IF($H{i}="مغلق","مغلق",IF(OR($I{i}>90,AND($I{i}>60,$E{i}>={MAT})),"تصعيد مدير مالي",IF(OR($I{i}>60,AND($I{i}>30,$E{i}>={MAT})),"تصعيد مسؤول اعلى",IF($I{i}>30,"متابعة موثقة بسبب","متابعة عادية")))))',
            BLUE, align=CENTER)
        extra = OPEN_EXTRA.get(seed[0], ["", ""]) if seed[0] else ["", ""]
        put(ws, i, 13, extra[0] or None, YELLOW, align=CENTER)
        put(ws, i, 14, extra[1] or None, YELLOW)
    tr = OPEN[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    put(ws, tr, 5, f'=SUMIFS(E{OPEN[0]}:E{OPEN[1]},H{OPEN[0]}:H{OPEN[1]},"<>مغلق",A{OPEN[0]}:A{OPEN[1]},"<>")',
        BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 10, f"=SUM(J{OPEN[0]}:J{OPEN[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"مستحق,مقدم,معلّق"', f"B{OPEN[0]}:B{OPEN[1]}", "نوع البند")
    add_validation(ws, '"مفتوح,قيد المتابعة,مغلق"', f"H{OPEN[0]}:H{OPEN[1]}", "حالة البند")
    add_validation(ws, '"غير محدد,يحل هذا الشهر,مرحل للشهر التالي,مغلق"', f"M{OPEN[0]}:M{OPEN[1]}", "قرار الترحيل")

    cr = EV[0] - 2
    title_row(ws, cr, "قائمة الأدلة والمستندات (SAMPLE)", 10)
    header_row(ws, cr + 1, ["الكود", "المستند", "الفرع", "الحالة", "المسؤول", "المهمة المرتبطة",
                            "", "", "", ""])
    for i in range(EV[0], EV[1] + 1):
        seed = SEED["evidence"][i - EV[0]] if i - EV[0] < len(SEED["evidence"]) else [None] * 6
        for col, val in enumerate(seed, 1):
            put(ws, i, col, val, YELLOW,
                align=CENTER if col in (1, 4, 6) else RIGHT)
    add_validation(ws, '"مستلم,ناقص,قيد المراجعة"', f"D{EV[0]}:D{EV[1]}", "حالة الدليل")

    # ---------------------------------------------------------- 6) جداول التسوية
    ws = wb.create_sheet("جداول التسوية")
    style_sheet(ws, "جداول التسوية",
                [9, 11, 26, 15, 16, 14, 12, 13, 13, 14, 12, 13, 11, 14, 13, 20, 18])
    title_row(ws, 1, "جداول المستحقات والمقدمات والاهلاك (SAMPLE) — الختامي = افتتاحي + اضافات − معترف به", 17)
    header_row(ws, 3, ["الكود", "النوع", "الجدول", "الفرع", "المسؤول", "افتتاحي",
                       "اضافات", "قيمة شهرية", "معترف به", "ختامي متبق",
                       "اشهر متبقية", "الحالة", "يوم الاستحقاق", "فحص حركة",
                       "درجة المخاطرة", "حالة الاعتماد", "المعتمد"])
    for i in range(SCHED[0], SCHED[1] + 1):
        seed = SCHEDULES_SEED[i - SCHED[0]] if i - SCHED[0] < len(SCHEDULES_SEED) else [None] * 11
        vals = [seed[0], seed[1], seed[2], seed[3], seed[4], seed[5], seed[6],
                seed[7], seed[8], None, None, seed[9], seed[10], None]
        for col, val in enumerate(vals, 1):
            if col in (10, 11, 14):
                continue
            fmt = NUM if col in (6, 7, 8, 9) else ('0' if col == 13 else None)
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 2, 12, 13) else RIGHT)
        put(ws, i, 10, f'=IF($A{i}="","",$F{i}+$G{i}-$I{i})', BLUE, fmt=NUM)
        put(ws, i, 11, f'=IF($A{i}="","",IF(AND($J{i}>0,$H{i}>0),ROUNDUP($J{i}/$H{i},0),0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 14, f'=IF($A{i}="","",$I{i}+$J{i}-$F{i}-$G{i})', BLUE, fmt=NUM, align=CENTER)
        extra = SCHED_EXTRA.get(seed[0], ["", "", ""]) if seed[0] else ["", "", ""]
        put(ws, i, 15, extra[0] or None, YELLOW, align=CENTER)
        put(ws, i, 16, extra[1] or None, YELLOW, align=CENTER)
        put(ws, i, 17, extra[2] or None, YELLOW)
    tr = SCHED[1] + 1
    put(ws, tr, 1, "الإجمالي", BLUE).font = BOLD
    for col in (6, 7, 9, 10, 14):
        letter = get_column_letter(col)
        put(ws, tr, col, f"=SUM({letter}{SCHED[0]}:{letter}{SCHED[1]})",
            BLUE, fmt=NUM).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:Q{SCHED[1]}"
    add_validation(ws, '"مستحق,مقدم,اهلاك"', f"B{SCHED[0]}:B{SCHED[1]}", "نوع الجدول")
    add_validation(ws, '"لم يبدأ,قيد التنفيذ,تم الاعتراف,مكتمل"',
                   f"L{SCHED[0]}:L{SCHED[1]}", "حالة الجدول")
    add_validation(ws, '"عالية,متوسطة,منخفضة"', f"O{SCHED[0]}:O{SCHED[1]}", "درجة المخاطرة")
    add_validation(ws, '"غير معتمد,معتمد,معتمد مع بنود مرحلة,محظور"', f"P{SCHED[0]}:P{SCHED[1]}", "حالة الاعتماد")

    # ---------------------------------------------------------- 7) حزمة التقارير والقفل
    ws = wb.create_sheet("حزمة التقارير والقفل")
    style_sheet(ws, "حزمة التقارير والقفل", [38, 12, 14, 44], landscape=False)
    title_row(ws, 1, "جاهزية حزمة تقارير الشهر وقفل الشهر (SAMPLE) — v3 2026-12-28", 4)
    header_row(ws, 3, ["مكون الحزمة", "الوزن", "النسبة", "ملحوظة"])
    t, c = TASKS, CAL
    pnl_flagged = (
        f"SUMPRODUCT(({S_PNL}!A{PNL[0]}:A{PNL[1]}<>\"\")*"
        f"(({S_PNL}!F{PNL[0]}:F{PNL[1]}>={THR}/100)+({S_PNL}!F{PNL[0]}:F{PNL[1]}<=-{THR}/100))*"
        f"(({S_PNL}!E{PNL[0]}:E{PNL[1]}>={MAT})+({S_PNL}!E{PNL[0]}:E{PNL[1]}<=-{MAT})))")
    components = [
        ("مهام مكتملة بالوزن", 30,
         f'=IF(SUM({S_TASKS}!H{t[0]}:H{t[1]})=0,0,SUM({S_TASKS}!L{t[0]}:L{t[1]})/SUM({S_TASKS}!H{t[0]}:H{t[1]}))'),
        ("تقارير فروع مسلمة", 15,
         f'=IF(COUNTA({S_TASKS}!A{c[0]}:A{c[1]})=0,0,COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")/COUNTA({S_TASKS}!A{c[0]}:A{c[1]}))'),
        ("قيود مراجعة او مرحلة", 15,
         f'=IF(COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})=0,0,(COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مُرحّلة"))/COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]}))'),
        ("حركات ميزان معلمة ومفسرة", 10,
         f'=IF(COUNTA({S_JRN}!A{TB[0]}:A{TB[1]})=0,0,IF(SUM({S_JRN}!G{TB[0]}:G{TB[1]})=0,1,(SUM({S_JRN}!G{TB[0]}:G{TB[1]})-SUM({S_JRN}!H{TB[0]}:H{TB[1]}))/SUM({S_JRN}!G{TB[0]}:G{TB[1]})))'),
        ("تباينات ارباح وخسائر معلمة ومفسرة", 10,
         f'=IF(COUNTA({S_PNL}!A{PNL[0]}:A{PNL[1]})=0,0,IF({pnl_flagged}=0,1,({pnl_flagged}-SUM({S_PNL}!J{PNL[0]}:J{PNL[1]}))/{pnl_flagged}))'),
        ("ادلة مستلمة", 10,
         f'=IF(COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})=0,0,COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")/COUNTA({S_PNL}!A{EV[0]}:A{EV[1]}))'),
        ("جداول تسوية معترف بها", 10,
         f'=IF(COUNTA(\'جداول التسوية\'!A{SCHED[0]}:A{SCHED[1]})=0,0,(COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"تم الاعتراف")+COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"مكتمل"))/COUNTA(\'جداول التسوية\'!A{SCHED[0]}:A{SCHED[1]}))'),
    ]
    for i, (label, weight, formula) in enumerate(components):
        r = 4 + i
        put(ws, r, 1, label, BLUE).font = BOLD
        put(ws, r, 2, weight, YELLOW, fmt='0', align=CENTER)
        put(ws, r, 3, formula, BLUE, fmt=PCT, align=CENTER).font = BOLD
        put(ws, r, 4, "", PatternFill("solid", fgColor="FFFFFF"))
    put(ws, 11, 1, "درجة جاهزية حزمة التقارير", BLUE).font = BOLD
    put(ws, 11, 2, "=SUM(B4:B10)", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 11, 3, "=SUMPRODUCT(B4:B10,C4:C10)/100", BLUE, fmt=PCT, align=CENTER).font = BOLD
    put(ws, 11, 4, "مجموع الاوزان يجب ان يكون 100", PatternFill("solid", fgColor="FFFFFF"))
    title_row(ws, 13, "عوائق الحزمة (اعداد حية)", 4)
    blockers = [
        ("مهام محظورة", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"محظورة")'),
        ("مهام متأخرة", f"=SUM({S_TASKS}!K{t[0]}:K{t[1]})"),
        ("تقارير فروع لم تسلم",
         f'=COUNTA({S_TASKS}!A{c[0]}:A{c[1]})-COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")'),
        ("قيود غير متوازنة",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})'),
        ("حركات ميزان بلا تفسير", f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})"),
        ("تباينات بلا تفسير", f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})"),
        ("ادلة ناقصة", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")'),
        ("جداول تسوية لم يعترف بها",
         f'=COUNTA(\'جداول التسوية\'!A{SCHED[0]}:A{SCHED[1]})-COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"تم الاعتراف")-COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"مكتمل")'),
        ("بنود مفتوحة متأخرة", f"=SUM({S_PNL}!J{OPEN[0]}:J{OPEN[1]})"),
    ]
    for i, (label, formula) in enumerate(blockers):
        r = 14 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 3, formula, BLUE, fmt='0', align=CENTER).font = BOLD
    lr = 14 + len(blockers) + 1
    title_row(ws, lr, "قفل الشهر وسجل التدقيق", 4)
    put(ws, lr + 1, 1, "الشهر", BLUE).font = BOLD
    put(ws, lr + 1, 2, f"={SET}!$B$7", BLUE, align=CENTER)
    put(ws, lr + 2, 1, "الشهر مقفل؟ (نعم/لا)", BLUE).font = BOLD
    put(ws, lr + 2, 2, "لا", YELLOW, align=CENTER)
    put(ws, lr + 3, 1, "سبب فتح القفل (موثق)", BLUE).font = BOLD
    put(ws, lr + 3, 2, None, YELLOW)
    ws.merge_cells(start_row=lr + 3, start_column=2, end_row=lr + 3, end_column=4)
    put(ws, lr + 4, 1, "الاصدار", BLUE).font = BOLD
    put(ws, lr + 4, 2, "v3 2026-12-28", BLUE, align=CENTER)
    header_row(ws, lr + 6, ["التاريخ والوقت", "الحدث", "الشهر", "التفاصيل او السبب"])
    for i in range(10):
        r = lr + 7 + i
        for col in range(1, 5):
            put(ws, r, col, None, YELLOW)
    add_validation(ws, '"نعم,لا"', f"B{lr + 2}", "قفل الشهر")
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 8) بوابة الجاهزية
    ws = wb.create_sheet("بوابة الجاهزية")
    style_sheet(ws, "بوابة الجاهزية", [46, 18, 52], landscape=False)
    title_row(ws, 1, "بوابة الجاهزية والمسار الحرج والاعتماد v3 (SAMPLE)", 3)
    header_row(ws, 3, ["عائق البوابة", "العدد", "ملحوظة"])
    gate_rows = [
        ("مهام حرجة محظورة", f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"محظورة")', "علم حرجة في ورقة المهام"),
        ("مهام حرجة متأخرة", f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!K{TASKS[0]}:K{TASKS[1]},1)', ""),
        ("مهام مكتملة ادلتها غير مكتملة", f'=SUMPRODUCT(({S_TASKS}!G{TASKS[0]}:G{TASKS[1]}="مكتملة")*({S_TASKS}!T{TASKS[0]}:T{TASKS[1]}>0)*({S_TASKS}!S{TASKS[0]}:S{TASKS[1]}<{S_TASKS}!T{TASKS[0]}:T{TASKS[1]}))', ""),
        ("قيود غير متوازنة", f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})', ""),
        ("تفسيرات ميزان ضعيفة او مفقودة", f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"مفقود")+COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"ضعيف")', "جودة التفسير"),
        ("تفسيرات تباين ضعيفة او مفقودة", f'=COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"مفقود")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"ضعيف")', ""),
        ("جداول عالية المخاطرة غير معتمدة او محظورة", f'=COUNTIFS(\'جداول التسوية\'!O{SCHED[0]}:O{SCHED[1]},"عالية",\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"غير معتمد")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"محظور")', "المعتمد غير المسؤول"),
        ("بنود مفتوحة فوق 90 يوم", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">90",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")', ""),
        ("بنود 61-90 بلا قرار ترحيل", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">60",{S_PNL}!I{OPEN[0]}:I{OPEN[1]},"<=90",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق",{S_PNL}!M{OPEN[0]}:M{OPEN[1]},"غير محدد")', ""),
        ("بنود مرحلة بلا سبب", f'=COUNTIFS({S_PNL}!M{OPEN[0]}:M{OPEN[1]},"مرحل للشهر التالي",{S_PNL}!N{OPEN[0]}:N{OPEN[1]},"")', "العمر الاصلي لا يتصفر"),
        ("تقارير فروع فات موعدها ولم تسلم", f'=COUNTIFS({S_TASKS}!E{CAL[0]}:E{CAL[1]},"<>تم التسليم",{S_TASKS}!A{CAL[0]}:A{CAL[1]},"<>",{S_TASKS}!D{CAL[0]}:D{CAL[1]},"<"&{ASOF})', ""),
    ]
    for i, (label, formula, note) in enumerate(gate_rows):
        r = 5 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 2, formula, BLUE, fmt='0', align=CENTER).font = BOLD
        put(ws, r, 3, note, PatternFill("solid", fgColor="FFFFFF"))
    put(ws, 4, 1, "إجمالي عوائق البوابة", BLUE).font = BOLD
    put(ws, 4, 2, f"=SUM(B5:B{4 + len(gate_rows)})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 4, 3, '=IF(B4=0,"✅ البوابة تمر","⛔ البوابة محظورة")', BLUE, align=CENTER).font = BOLD
    gr = 6 + len(gate_rows)
    put(ws, gr, 1, "مهام حرجة مكتملة / كل الحرجة", BLUE).font = BOLD
    put(ws, gr, 2, f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"مكتملة")&" / "&COUNTIF({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم")', BLUE, align=CENTER)
    put(ws, gr + 1, 1, "جداول معتمدة / كل الجداول", BLUE).font = BOLD
    put(ws, gr + 1, 2, f'=(COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود مرحلة"))&" / "&COUNTA(\'جداول التسوية\'!A{SCHED[0]}:A{SCHED[1]})', BLUE, align=CENTER)
    put(ws, gr + 2, 1, "تفسيرات كاملة الجودة", BLUE).font = BOLD
    put(ws, gr + 2, 2, f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"كامل")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"كامل")', BLUE, fmt='0', align=CENTER)
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 9) لوحة المؤشرات
    ws = wb.create_sheet("لوحة المؤشرات")
    style_sheet(ws, "لوحة المؤشرات", [44, 20, 44], landscape=False)
    title_row(ws, 1, "لوحة مؤشرات برج متابعة تقارير نهاية الشهر (SAMPLE)", 3)
    t, c = TASKS, CAL
    kpis = [
        ("الفترة", f"={SET}!$B$3", None, "من ورقة الإعدادات"),
        ("اليوم المرجعي", f"={ASOF}", '0', "0 = آخر يوم بالشهر"),
        ("نسبة جاهزية التقارير (مرجحة بالأوزان)",
         f'=IF(SUM({S_TASKS}!H{t[0]}:H{t[1]})=0,0,SUM({S_TASKS}!L{t[0]}:L{t[1]})/SUM({S_TASKS}!H{t[0]}:H{t[1]}))',
         PCT, "أوزان المكتملة ÷ الأوزان الكلية"),
        ("إجمالي المهام", f'=COUNTA({S_TASKS}!A{t[0]}:A{t[1]})', '0', ""),
        ("مهام مكتملة", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"مكتملة")', '0', ""),
        ("مهام متأخرة", f"=SUM({S_TASKS}!K{t[0]}:K{t[1]})", '0', "استحقاق قبل اليوم المرجعي ولم تكتمل"),
        ("مهام محظورة", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"محظورة")', '0', ""),
        ("تقارير فروع مُسلَّمة",
         f'=COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")', '0', ""),
        ("تقارير فروع في الموعد %",
         f'=IF(COUNTA({S_TASKS}!A{c[0]}:A{c[1]})=0,0,SUM({S_TASKS}!G{c[0]}:G{c[1]})/COUNTA({S_TASKS}!A{c[0]}:A{c[1]}))',
         PCT, "في الموعد ÷ إجمالي التقارير المطلوبة"),
        ("قيود مُرحّلة", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مُرحّلة")', '0', "حالة فقط"),
        ("قيود تمت مراجعتها", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")', '0', ""),
        ("قيود مسودة", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مسودة")', '0', ""),
        ("قيود غير متوازنة",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})', '0',
         "يجب تصحيحها قبل أي ترحيل"),
        ("حركات ميزان مُعلَّمة", f"=SUM({S_JRN}!G{TB[0]}:G{TB[1]})", '0', "تجاوزت حدي النسبة والأهمية"),
        ("حركات ميزان بلا تفسير", f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})", '0', ""),
        ("تباينات P&L بلا تفسير", f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})", '0', ""),
        ("قيمة البنود المفتوحة (جنيه)",
         f'=SUMIFS({S_PNL}!E{OPEN[0]}:E{OPEN[1]},{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق",{S_PNL}!A{OPEN[0]}:A{OPEN[1]},"<>")',
         NUM, "عدا المغلقة"),
        ("بنود مفتوحة متأخرة", f"=SUM({S_PNL}!J{OPEN[0]}:J{OPEN[1]})", '0', ""),
        ("أدلة مستلمة", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")', '0', ""),
        ("أدلة ناقصة", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")', '0', ""),
        ("إجمالي الأدلة", f'=COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})', '0', ""),
        ("درجة جاهزية حزمة التقارير", "='حزمة التقارير والقفل'!C11", PCT,
         "مكونات واوزان في ورقة حزمة التقارير والقفل"),
        ("جداول تسوية: رصيد ختامي متبق (جنيه)",
         f"=SUM('جداول التسوية'!J{SCHED[0]}:J{SCHED[1]})", NUM,
         "افتتاحي + اضافات − معترف به"),
        ("جداول تسوية معترف بها",
         f'=COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"تم الاعتراف")+COUNTIF(\'جداول التسوية\'!L{SCHED[0]}:L{SCHED[1]},"مكتمل")',
         '0', ""),
        ("بوابة الجاهزية", "='بوابة الجاهزية'!C4", None, "قرار ثنائي غير درجة الحزمة"),
        ("عوائق البوابة", "='بوابة الجاهزية'!B4", '0', ""),
        ("جداول معتمدة", f'=COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود مرحلة")', '0', ""),
        ("تفسيرات كاملة الجودة", f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"كامل")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"كامل")', '0', ""),
        ("بنود فوق 60 يوم", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">60",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")', '0', ""),
        ("بنود مرحلة للشهر التالي", f'=COUNTIF({S_PNL}!M{OPEN[0]}:M{OPEN[1]},"مرحل للشهر التالي")', '0', ""),
        ("الاصدار", "v3 2026-12-28", None, ""),
    ]
    header_row(ws, 3, ["المؤشر", "القيمة", "ملحوظة"])
    for i, (label, formula, fmt, note) in enumerate(kpis):
        r = 4 + i
        put(ws, r, 1, label, BLUE).font = BOLD
        put(ws, r, 2, formula, BLUE, fmt=fmt, align=CENTER).font = BOLD
        put(ws, r, 3, note, PatternFill("solid", fgColor="FFFFFF"))
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 9) فحوصات صفرية
    ws = wb.create_sheet("فحوصات صفرية")
    style_sheet(ws, "فحوصات صفرية", [52, 18, 18, 20], landscape=False)
    title_row(ws, 1, "فحوص صفرية — كلها يجب أن تكون صفرًا (SAMPLE)", 4)
    header_row(ws, 3, ["الفحص", "القيمة", "المتوقع", "الحالة"])
    t = TASKS
    checks = [
        ("مجموع حالات المهام − إجمالي المهام",
         f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"لم تبدأ")+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"قيد التنفيذ")'
         f'+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"مكتملة")+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"محظورة")'
         f'-COUNTA({S_TASKS}!A{t[0]}:A{t[1]})'),
        ("قيود (مُرحّلة+مراجعة+مسودة) − إجمالي القيود",
         f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مُرحّلة")+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")'
         f'+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مسودة")-COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})'),
        ("الوزن الكلي − (أوزان مكتملة + أوزان غير مكتملة)",
         f'=SUM({S_TASKS}!H{t[0]}:H{t[1]})-SUM({S_TASKS}!L{t[0]}:L{t[1]})'
         f'-SUMPRODUCT(({S_TASKS}!G{t[0]}:G{t[1]}<>"مكتملة")*{S_TASKS}!H{t[0]}:H{t[1]})'),
        ("مجموع حالات الأدلة − إجمالي الأدلة",
         f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")+COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")'
         f'+COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"قيد المراجعة")-COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})'),
        ("قيود غير متوازنة (يجب أن تكون صفرًا قبل الترحيل)",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})'),
        ("مهام متأخرة + محظورة بلا عائق مكتوب (تنبيه جودة)",
         f'=COUNTIFS({S_TASKS}!G{t[0]}:G{t[1]},"محظورة",{S_TASKS}!I{t[0]}:I{t[1]},"")'),
        ("حركات ميزان بلا تفسير (تنبيه جودة)",
         f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})"),
        ("تباينات P&L بلا تفسير (تنبيه جودة)",
         f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})"),
        ("جداول التسوية: معترف به + ختامي − افتتاحي − اضافات",
         f"=SUM('جداول التسوية'!N{SCHED[0]}:N{SCHED[1]})"),
        ("اوزان مكونات حزمة التقارير − 100",
         "='حزمة التقارير والقفل'!B11-100"),
        ("حالات اعتماد الجداول − إجمالي الجداول",
         f'=COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"غير معتمد")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود مرحلة")+COUNTIF(\'جداول التسوية\'!P{SCHED[0]}:P{SCHED[1]},"محظور")-COUNTA(\'جداول التسوية\'!A{SCHED[0]}:A{SCHED[1]})'),
        ("فئات عمر البنود − البنود غير المغلقة",
         f'=COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"0-30")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"31-60")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"61-90")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"فوق 90")-COUNTIFS({S_PNL}!A{OPEN[0]}:A{OPEN[1]},"<>",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")'),
        ("مهام حرجة (مكتملة+غير مكتملة) − كل الحرجة",
         f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"مكتملة")+COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"<>مكتملة")-COUNTIF({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم")'),
    ]
    for i, (label, formula) in enumerate(checks):
        r = 4 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 2, formula, BLUE, fmt='0', align=CENTER).font = BOLD
        put(ws, r, 3, 0, YELLOW, fmt='0', align=CENTER)
        put(ws, r, 4, f'=IF($B{r}=$C{r},"✅ صفر","⚠ راجع")', BLUE, align=CENTER)
    put(ws, 4 + len(checks) + 1, 1,
        "ملحوظة: الفحوص الأربعة الأولى صفرية بطبيعتها؛ تنبيهات الجودة بعدها "
        "تُصفَّر بإكمال التفسيرات والعوائق وتصحيح القيود غير المتوازنة.", BLUE)
    ws.merge_cells(start_row=4 + len(checks) + 1, start_column=1,
                   end_row=4 + len(checks) + 1, end_column=4)
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 11) شرح اخيرا
    ws = wb.create_sheet("شرح واستخدام")
    style_sheet(ws, "شرح واستخدام", [28, 95], landscape=False)
    title_row(ws, 1, "برج متابعة تقارير نهاية الشهر — شرح واستخدام (SAMPLE)", 2)
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, BLUE, align=RIGHT).font = BOLD
        c = put(ws, r, 2, v, PatternFill("solid", fgColor="FFFFFF"))
        c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 42
        r += 1
    ws.freeze_panes = "A3"
    for sheet in wb.worksheets:
        if sheet.title == "الرئيسية":
            continue
        for col in range(1, 21):
            cell = sheet.cell(row=2, column=col)
            if cell.value in (None, ""):
                cell.value = "الرئيسية"
                cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'الرئيسية'!A1")
                cell.font = Font(bold=True, color="0563C1", underline="single")
                cell.alignment = CENTER
                break
    wb.active = wb["الرئيسية"]
    wb.save(OUT)
    print(f"saved {OUT}")


if __name__ == "__main__":
    build()
