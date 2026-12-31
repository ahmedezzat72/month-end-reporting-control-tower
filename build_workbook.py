#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build the English Excel companion for the Month-End Reporting
Dashboard. Fictional SAMPLE data only; status values stay Arabic to match
the web app data.

Version 4 (31/12/2026). 13 sheets: Home / Settings / Tasks-Calendar /
Journals-TB / Variance-Open-Evidence / Schedules / Pack-Close / Gate /
Working-Calendar / Deliveries / Summary / Checks / Guide (last).
Detail sheets come before Summary. Navy/teal identity, yellow = input,
blue = formula. Dates are real Excel date cells formatted dd/mm/yyyy.
No macros, no external links.
Run:  python3 build_workbook.py
"""
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.worksheet.datavalidation import DataValidation

SEED = {'period': 'ديسمبر 2026 (SAMPLE)', 'asOfDay': 1, 'thresholdPct': 15, 'materiality': 10000, 'tasks': [['T01', 'تجميع مبيعات وتحصيلات Branch اليومية', 'فرع الشمال', 'محاسب Branch', 'إيرادات', 0, 'مكتملة', 3, '', 'كشف مبيعات وتحصيلات'], ['T02', 'تجميع مبيعات وتحصيلات Branch اليومية', 'فرع الجنوب', 'محاسب Branch', 'إيرادات', 0, 'مكتملة', 3, '', 'كشف مبيعات وتحصيلات'], ['T03', 'تجميع مبيعات وتحصيلات Branch اليومية', 'فرع الوسط', 'محاسب Branch', 'إيرادات', 0, 'قيد التنفيذ', 3, 'تأخر كشف تحصيلات يوم أخير', 'كشف مبيعات وتحصيلات'], ['T04', 'مراجعة فروق النقدية اليومية ومتابعتها', 'فرع الشمال', 'محاسب Branch', 'نقدية', 0, 'مكتملة', 2, '', 'محضر عد نقدية'], ['T05', 'مراجعة فروق النقدية اليومية ومتابعتها', 'فرع الجنوب', 'محاسب Branch', 'نقدية', 0, 'متوقفة بسبب عائق', 2, 'فرق نقدية بلا تفسير مكتوب', 'محضر عد نقدية'], ['T06', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الشمال', 'محاسب + أمين مخزن', 'مخزون', 0, 'مكتملة', 3, '', 'كشوف جرد موقعة'], ['T07', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الجنوب', 'محاسب + أمين مخزن', 'مخزون', 1, 'قيد التنفيذ', 3, '', 'كشوف جرد موقعة'], ['T08', 'جرد مخزون نهاية الشهر مع أمين المخزن', 'فرع الوسط', 'محاسب + أمين مخزن', 'مخزون', 1, 'لم تبدأ', 3, '', 'كشوف جرد موقعة'], ['T09', 'مراجعة عمولات منصات التوصيل والدفع', 'الإدارة المالية', 'محاسب التقارير', 'إيرادات', 2, 'قيد التنفيذ', 2, '', 'كشوف عمولات المنصات'], ['T10', 'تجميع السلف والخصومات الشهرية', 'الإدارة المالية', 'محاسب التقارير', 'أفراد', 1, 'مكتملة', 2, '', 'كشف سلف وخصومات'], ['T11', 'مراجعة حركة ميزان المراجعة وExplanationات', 'الإدارة المالية', 'محاسب التقارير', 'مراجعة', 3, 'لم تبدأ', 3, '', 'ميزان مراجعة + تفسيرات'], ['T12', 'تجهيز قائمة أرباح وخسائر لكل فرع', 'الإدارة المالية', 'محاسب التقارير', 'تقارير', 4, 'لم تبدأ', 3, '', 'قائمة أرباح وخسائر لكل فرع'], ['T13', 'تفسير تباينات الأرباح والخسائر الكبيرة', 'الإدارة المالية', 'محاسب التقارير', 'مراجعة', 4, 'لم تبدأ', 2, '', 'مذكرة تفسير تباينات'], ['T14', 'متابعة البنود المعلقة والمستحقات والمقدمات', 'الإدارة المالية', 'محاسب التقارير', 'بنود مفتوحة', 2, 'قيد التنفيذ', 2, '', 'قائمة بنود مفتوحة'], ['T15', 'أرشفة مستندات وأدلة الشهر', 'الإدارة المالية', 'مساعد محاسب', 'أدلة', 5, 'لم تبدأ', 1, '', 'فهرس أدلة'], ['T16', 'مطابقة كشوف البنك الشهرية (متابعة فقط)', 'الإدارة المالية', 'محاسب الخزينة', 'بنوك', 2, 'متوقفة بسبب عائق', 2, 'كشف بنك فرع الجنوب لم يصل', 'كشوف بنك'], ['T17', 'مراجعة قيود التسوية قبل الترحيل', 'الإدارة المالية', 'محاسب التقارير', 'قيود', 3, 'قيد التنفيذ', 2, '', 'قائمة قيود مراجعة'], ['T18', 'إرسال ملف تقارير الشهر للإدارة', 'الإدارة المالية', 'محاسب التقارير', 'تقارير', 5, 'لم تبدأ', 2, '', 'ملف تقارير الشهر النهائي']], 'calendar': [['C01', 'فرع الشمال', 'تقرير مبيعات وتحصيلات الشهر', 0, 'تم التسليم', 0], ['C02', 'فرع الجنوب', 'تقرير مبيعات وتحصيلات الشهر', 0, 'تم التسليم', 1], ['C03', 'فرع الوسط', 'تقرير مبيعات وتحصيلات الشهر', 0, 'متأخر', None], ['C04', 'فرع الشمال', 'كشوف جرد نهاية الشهر', 1, 'تم التسليم', 1], ['C05', 'فرع الجنوب', 'كشوف جرد نهاية الشهر', 1, 'قيد الإعداد', None], ['C06', 'فرع الوسط', 'كشوف جرد نهاية الشهر', 1, 'لم يبدأ', None], ['C07', 'فرع الشمال', 'كشف سلف وخصومات Branch', 1, 'تم التسليم', 0], ['C08', 'فرع الجنوب', 'كشف سلف وخصومات Branch', 1, 'تم التسليم', 1], ['C09', 'فرع الوسط', 'كشف سلف وخصومات Branch', 1, 'قيد الإعداد', None]], 'journals': [['J01', 'JV-1201', 'تسوية مصروفات مستحقة — مرافق', 'الإدارة المالية', 18500, 18500, 'تم ترحيلها', 'مساعد محاسب', 'محاسب التقارير', 2], ['J02', 'JV-1202', 'توزيع جزء من مصروفات مقدمة على الشهور', 'الإدارة المالية', 9200, 9200, 'تمت مراجعتها', 'مساعد محاسب', 'محاسب التقارير', 2], ['J03', 'JV-1203', 'تسوية عمولات منصات توصيل', 'فرع الشمال', 14750, 14750, 'تم ترحيلها', 'محاسب Branch', 'محاسب التقارير', 1], ['J04', 'JV-1204', 'تسوية فروق جرد مخزون', 'فرع الشمال', 6300, 6300, 'تمت مراجعتها', 'محاسب Branch', 'محاسب التقارير', 3], ['J05', 'JV-1205', 'مستحقات صيانة دورية', 'فرع الجنوب', 11200, 11200, 'مسودة', 'محاسب Branch', '', 3], ['J06', 'JV-1206', 'تسوية سلف موظفين على الرواتب', 'الإدارة المالية', 27800, 27800, 'تم ترحيلها', 'محاسب التقارير', 'مدير مالي', 1], ['J07', 'JV-1207', 'إيرادات مستحقة — خدمات', 'فرع الوسط', 8400, 8400, 'مسودة', 'محاسب Branch', '', 3], ['J08', 'JV-1208', 'تسوية تأمين مقدم', 'الإدارة المالية', 4500, 4500, 'تمت مراجعتها', 'مساعد محاسب', 'محاسب التقارير', 2], ['J09', 'JV-1209', 'مخصص مصروفات تشغيل', 'فرع الجنوب', 15900, 15900, 'مسودة', 'محاسب Branch', '', 4], ['J10', 'JV-1210', 'تسوية تحصيلات بطاقات معلقة', 'فرع الوسط', 22100, 21900, 'مسودة', 'محاسب Branch', '', 2]], 'tb': [['نقدية بالخزينة', 'مجمع الفروع', 96400, 88250, 'سداد موردين آخر الشهر'], ['بنوك — حسابات جارية', 'مجمع الفروع', 412300, 468900, ''], ['عملاء ومنصات توصيل', 'مجمع الفروع', 58700, 91300, ''], ['مخزون مواد وخامات', 'مجمع الفروع', 143800, 128400, 'استهلاك موسمي أعلى'], ['مصروفات مقدمة', 'مجمع الفروع', 27600, 18400, 'توزيع شهري منتظم على الشهور'], ['موردون', 'مجمع الفروع', 176500, 231800, ''], ['مصروفات مستحقة', 'مجمع الفروع', 32100, 48900, 'مرافق وصيانة مستحقة'], ['سلف موظفين', 'مجمع الفروع', 19800, 12400, 'خصم سلف من رواتب الشهر'], ['إيرادات مبيعات', 'مجمع الفروع', 842000, 918500, 'نمو مبيعات فرع الشمال'], ['تكلفة مواد مستهلكة', 'مجمع الفروع', 286400, 341900, ''], ['مصروفات تشغيل', 'مجمع الفروع', 198700, 207300, ''], ['عمولات منصات وبنوك', 'مجمع الفروع', 31200, 39850, '']], 'pnl': [['إيرادات المبيعات', 'فرع الشمال', 340000, 371200, 'محاسب التقارير', 'حملة موسمية ناجحة', 'تم Explanation'], ['إيرادات المبيعات', 'فرع الجنوب', 295000, 281400, 'محاسب التقارير', '', 'بانتظار Explanation'], ['إيرادات المبيعات', 'فرع الوسط', 260000, 265900, 'محاسب التقارير', 'ضمن Scope المقبول', 'تم Explanation'], ['تكلفة المواد', 'فرع الشمال', 108800, 126500, 'محاسب Branch', '', 'بانتظار Explanation'], ['تكلفة المواد', 'فرع الجنوب', 94400, 101200, 'محاسب Branch', 'ارتفاع أسعار خامات', 'تم Explanation'], ['تكلفة المواد', 'فرع الوسط', 83200, 114200, 'محاسب Branch', '', 'بانتظار Explanation'], ['مصروفات تشغيل', 'مجمع الفروع', 195000, 207300, 'محاسب التقارير', 'صيانة طارئة', 'تم Explanation'], ['عمولات منصات وبنوك', 'مجمع الفروع', 32000, 39850, 'محاسب التقارير', '', 'بانتظار Explanation']], 'openItems': [['O01', 'مستحق', 'فاتورة مرافق مستحقة لم تصل بعد', 'فرع الجنوب', 7400, 'محاسب Branch', 2, 'مفتوح', 6], ['O02', 'مستحق', 'مستحقات صيانة دورية', 'فرع الجنوب', 11200, 'محاسب Branch', 3, 'مفتوح', 12], ['O03', 'مقدم', 'تأمين مقدم يوزع على الشهور', 'الإدارة المالية', 13500, 'مساعد محاسب', 2, 'قيد المتابعة', 45], ['O04', 'مقدم', 'إيجار مقدم — ربع سنوي', 'فرع الشمال', 36000, 'محاسب التقارير', 2, 'قيد المتابعة', 30], ['O05', 'معلق', 'تحصيلات بطاقات معلقة بالبنك', 'فرع الوسط', 22100, 'محاسب الخزينة', 1, 'مفتوح', 4], ['O06', 'معلق', 'فرق نقدية قيد التحقق', 'فرع الجنوب', 1350, 'محاسب Branch', 0, 'مفتوح', 2], ['O07', 'مستحق', 'عمولات منصات مستحقة', 'الإدارة المالية', 9800, 'محاسب التقارير', 2, 'قيد المتابعة', 8], ['O08', 'معلق', 'شيك مورد لم يصرف بعد', 'الإدارة المالية', 15400, 'محاسب الخزينة', 4, 'قيد المتابعة', 15]], 'evidence': [['E01', 'كشف مبيعات وتحصيلات — فرع الشمال', 'فرع الشمال', 'مستلم', 'محاسب Branch', 'T01'], ['E02', 'كشف مبيعات وتحصيلات — فرع الجنوب', 'فرع الجنوب', 'مستلم', 'محاسب Branch', 'T02'], ['E03', 'كشف مبيعات وتحصيلات — فرع الوسط', 'فرع الوسط', 'ناقص', 'محاسب Branch', 'T03'], ['E04', 'محاضر عد نقدية الفروع', 'مجمع الفروع', 'قيد المراجعة', 'محاسب الخزينة', 'T04'], ['E05', 'كشوف جرد موقعة — فرع الشمال', 'فرع الشمال', 'مستلم', 'أمين مخزن', 'T06'], ['E06', 'كشوف جرد موقعة — فرع الجنوب', 'فرع الجنوب', 'قيد المراجعة', 'أمين مخزن', 'T07'], ['E07', 'كشوف جرد موقعة — فرع الوسط', 'فرع الوسط', 'ناقص', 'أمين مخزن', 'T08'], ['E08', 'كشوف عمولات المنصات', 'الإدارة المالية', 'قيد المراجعة', 'محاسب التقارير', 'T09'], ['E09', 'كشف سلف وخصومات الشهر', 'الإدارة المالية', 'مستلم', 'محاسب التقارير', 'T10'], ['E10', 'كشوف بنك الشهر', 'الإدارة المالية', 'ناقص', 'محاسب الخزينة', 'T16']]}

TASK_EXTRA = {
    "T03": ["", "طلب كشف اليوم الأخير من Branch", ""],
    "T05": ["", "طلب تفسير مكتوب من أمين الخزينة", "تصعيد لمدير Branch إذا لم يصل Explanation اليوم"],
    "T07": ["", "إكمال عد الأصناف المتبقية", ""],
    "T09": ["", "مطابقة كشوف المنصات مع التحصيلات", ""],
    "T11": ["T03", "", ""], "T12": ["T11", "", ""], "T13": ["T12", "", ""],
    "T14": ["", "مراجعة البنود الأقدم أولا", ""],
    "T15": ["T14", "", ""],
    "T16": ["", "طلب كشف البنك من البنك وBranch", "تصعيد لمحاسب الخزينة والبنك"],
    "T17": ["T09", "مراجعة قيود التسوية المسودة", ""], "T18": ["T13", "", ""],
}
SCHEDULES_SEED = [
    ["S01", "مستحق", "مرافق مستحقة", "فرع الجنوب", "محاسب Branch", 32100, 18500, 16800, 16800, "تم الاعتراف", 2],
    ["S02", "مقدم", "تأمين مقدم", "الإدارة المالية", "مساعد محاسب", 18400, 0, 4600, 4600, "تم الاعتراف", 2],
    ["S03", "مقدم", "إيجار مقدم فرع الشمال", "فرع الشمال", "محاسب التقارير", 36000, 0, 12000, 12000, "تم الاعتراف", 2],
    ["S04", "إهلاك", "إهلاك معدات مطبخ", "مجمع الفروع", "محاسب التقارير", 148500, 0, 8250, 8250, "تم الاعتراف", 3],
    ["S05", "مستحق", "صيانة دورية مستحقة", "فرع الجنوب", "محاسب Branch", 11200, 5600, 5600, 0, "لم يبدأ", 3],
    ["S06", "إهلاك", "إهلاك أثاث وتجهيزات", "مجمع الفروع", "مساعد محاسب", 67200, 0, 4200, 0, "قيد التنفيذ", 3],
]
SCHED = (4, 23)
TB_EXTRA = {0: [8000, "توقيت", "كشف سداد موردين"], 3: [12000, "متكرر", "كشوف جرد"],
    4: [9200, "متكرر", "جدول مقدمات"], 6: [15000, "توقيت", "فواتير مرافق وصيانة"],
    7: [7000, "متكرر", "كشف سلف"], 8: [60000, "مرة واحدة", "تقرير مبيعات فرع الشمال"]}
PNL_EXTRA = {0: [28000, "مرة واحدة", "تقرير حملة موسمية"], 2: [5900, "متكرر", "تقرير مبيعات"],
    4: [5000, "متكرر", "فواتير خامات"], 6: [11000, "مرة واحدة", "فاتورة صيانة طارئة"]}
OPEN_EXTRA = {"O01": ["يحل هذا الشهر", ""], "O02": ["يحل هذا الشهر", ""],
    "O03": ["منقول إلى الشهر التالي", "تأمين سنوي يوزع على الشهور ويبقى بعمره الأصلي"],
    "O04": ["منقول إلى الشهر التالي", "إيجار ربع سنوي يوزع على الشهور"],
    "O05": ["يحل هذا الشهر", ""], "O06": ["يحل هذا الشهر", ""],
    "O07": ["يحل هذا الشهر", ""], "O08": ["غير محدد", ""]}
SCHED_EXTRA = {"S01": ["عالية", "معتمد", "محاسب التقارير"],
    "S02": ["منخفضة", "معتمد", "محاسب التقارير"],
    "S03": ["متوسطة", "معتمد مع بنود منقولة", "مدير مالي"],
    "S04": ["متوسطة", "معتمد", "مدير مالي"],
    "S05": ["عالية", "غير معتمد", ""], "S06": ["متوسطة", "غير معتمد", ""]}
CRITICAL = {"T03", "T11", "T12", "T13", "T18"}

OUT = Path(__file__).resolve().parent / "month-end-reporting-control-tower.xlsx"

NAVY = "123F48"
TEAL = "17505A"
YELLOW = PatternFill("solid", fgColor="FFF2CC")   # inputs
BLUE = PatternFill("solid", fgColor="DDEBF7")     # formulas
HEAD_FILL = PatternFill("solid", fgColor=TEAL)
TITLE_FILL = PatternFill("solid", fgColor=NAVY)
HEAD_FONT = Font(name="Tajawal", bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(name="Tajawal", bold=True, color="FFFFFF", size=14)
BOLD = Font(name="Tajawal", bold=True, size=11)
THIN = Border(*[Side(style="thin", color="C9DDD8")] * 4)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="left", vertical="center", wrap_text=True)
NUM = '#,##0'
PCT = '0.0%'

SET = "'Settings'"
ASOF = f"{SET}!$B$4"
MONTH = f"{SET}!$B$7"
DATEFMT = "dd/mm/yyyy"
THR = f"{SET}!$B$5"
MAT = f"{SET}!$B$6"
CEIL = f"{SET}!$B$14"
WEEKEND = f"{SET}!$B$15"
TARGET = f"{SET}!$B$16"
HOLIDAYS = "'Working-Calendar'!$B$23:$B$42"
TASK_DONE = {"T01": (0, "محاسب التقارير"), "T02": (0, "محاسب التقارير"),
             "T04": (1, "محاسب الخزينة"), "T06": (0, "محاسب التقارير"),
             "T10": (1, "مدير مالي")}
DELIVERIES_SEED = [
    ["D01", "المدير المالي", "الإدارة المالية", "بريد الكتروني",
     "نسخة اولية من ملف تقارير الشهر", 1, "بانتظار الاعتماد", None, "نسخة اولية قبل اكتمال القرار"],
    ["D02", "مدير العمليات", "الإدارة المالية", "تسليم باليد",
     "ملخص مبيعات وتحصيلات الفروع", 0, "تم الاعتماد", 1, ""],
]
DELIV = (4, 23)

# section row ranges (capacity includes spare rows for monthly rollover)
TASKS = (4, 43)      # مهام
CAL = (48, 67)       # تقويم الفروع
JRN = (4, 28)        # قيود
TB = (33, 62)        # ميزان مراجعة
PNL = (4, 28)        # تباينات
OPEN = (33, 57)      # بنود مفتوحة
EV = (62, 86)        # أدلة

S_TASKS = "'Tasks-Calendar'"
S_JRN = "'Journals-TB'"
S_PNL = "'Variance-Open-Evidence'"


def style_sheet(ws, title, widths, landscape=True):
    ws.sheet_view.rightToLeft = False
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows = "1:3"
    ws.oddHeader.center.text = title + " (SAMPLE)"
    ws.oddFooter.center.text = "Page &P of &N - fictional SAMPLE data"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def title_row(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    c.fill = TITLE_FILL
    c.alignment = Alignment(horizontal="left", vertical="center")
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
    c.font = Font(name="Tajawal", size=11)
    c.fill = fill
    c.border = THIN
    c.alignment = align
    if fmt:
        c.number_format = fmt
    return c


def add_validation(ws, formula, rng, prompt):
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showDropDown=False, promptTitle="Choose", prompt=prompt)
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def build():
    wb = Workbook()

    # ---------------------------------------------------------- 1) Home
    ws = wb.active
    ws.title = "Home"
    style_sheet(ws, "Home", [34, 80, 22], landscape=False)
    title_row(ws, 1, "لوحة متابعة تقارير نهاية الشهر، Version 3 — Home (بيانات SAMPLE التجريبية الخيالية)", 3)
    put(ws, 2, 1, "Reporting readiness", BLUE).font = BOLD
    put(ws, 2, 2, f"=IF(SUM('Tasks-Calendar'!H{TASKS[0]}:H{TASKS[1]})=0,0,SUM('Tasks-Calendar'!L{TASKS[0]}:L{TASKS[1]})/SUM('Tasks-Calendar'!H{TASKS[0]}:H{TASKS[1]}))", BLUE, fmt=PCT, align=CENTER).font = BOLD
    put(ws, 2, 3, "Ready-to-send decision on the Gate sheet", BLUE, align=CENTER)
    nav = [
        ("Settings", "Period, month, as-of date, flag threshold and materiality"),
        ("Tasks-Calendar", "Tasks with owner, due date and dependencies, plus branch reporting calendar"),
        ("Journals-TB", "Journal readiness status, trial-balance movements and explanation quality"),
        ("Variance-Open-Evidence", "P&L variances, open items by age, evidence documents"),
        ("Schedules", "Accrual, prepaid and depreciation schedules with risk tier and certification"),
        ("Pack-Close", "Pack readiness score, month lock and action log"),
        ("Gate", "Binary ready or not-ready decision and its blockers"),
        ("Working-Calendar", "WD0 to WD+10 actual dates, holidays and task counts per working day"),
        ("Deliveries", "Pack delivery log with recipient acknowledgement"),
        ("Summary", "All indicators in one place"),
        ("Checks", "Checks that must come to zero"),
        ("Guide", "Full guide on the last sheet"),
    ]
    r = 4
    for name, desc in nav:
        c = put(ws, r, 1, name, BLUE)
        c.hyperlink = Hyperlink(ref=c.coordinate, location=f"'{name}'!A1")
        c.font = Font(name="Tajawal", bold=True, color="17505A", underline="single")
        put(ws, r, 2, desc, PatternFill("solid", fgColor="FFFFFF"))
        put(ws, r, 3, "Open", BLUE, align=CENTER)
        ws.row_dimensions[r].height = 30
        r += 1
    put(ws, r + 1, 1, "New month", BLUE).font = BOLD
    put(ws, r + 1, 2, "Copy the file, clear only yellow cells, keep blue formulas, update Settings. SAMPLE data is fictional.", PatternFill("solid", fgColor="FFFFFF"))
    lines = [
        ("Purpose", "Month-end reporting coordination and review: tasks with owner, due date and status, branch reporting calendar, journal readiness status, trial-balance movement review, P&L variance explanations, open items, evidence, working-day calendar, pack delivery log."),
        ("Honest scope", "A reporting follow-up and learning tool. It does not run a full month-end close and does not post journals to any accounting system, and it is not a substitute for a qualified accountant reviewing real data."),
        ("Data", "All names and numbers are fictional SAMPLE data for display and learning. Do not put real company data in a public copy."),
        ("Colours", "Yellow cells are manual input, blue cells are formulas: do not type over blue cells."),
        ("New month", "Copy the file, clear only the yellow cells and keep the blue formulas, update Settings, and start again. Spare formula rows are ready in every section. In the web app, Start new month copies recurring tasks only, carries open items with their age, and rolls schedule closing into opening."),
        ("Dates and as-of", "All dates are real date cells shown DD/MM/YYYY. Due offsets are days after month end: 0 is the last day, 1 the next day, -1 the day before. A task is late when its due date is before the as-of date and it is not complete."),
        ("Working-day calendar", "WD0 is the last working day of the month and WD+1 the first working day after it, skipping the weekend code in Settings (0000110 = Friday and Saturday) and the holiday list on Working-Calendar. Actual completed day and reviewer (not the owner) give the on-time rate."),
        ("Pack delivery", "Deliveries sheet logs recipient, channel, contents, sent day and recipient acknowledgement day. Acknowledgement is never before sending. Compare the first acknowledged delivery with the target day in Settings."),
        ("Flag threshold", "A trial-balance movement or P&L variance is flagged when it reaches both the percent threshold and the materiality amount, or changes sign, or starts from zero, or reaches the large-amount ceiling when set above zero. The reason column shows why."),
        ("Readiness", "Reporting readiness is weighted: completed task weight divided by total task weight. The pack score weights are declared on Pack-Close and must total 100."),
        ("Gate", "The Gate decision is binary ready or not ready, separate from the weighted pack score. Critical-path tasks are marked yes on Tasks-Calendar. Explanation quality needs a written reason, a driver amount covering 80% of the movement, a nature and an evidence reference. Schedule certification needs a certifier other than the owner, and a carried open item needs a reason and keeps its original age."),
        ("Month lock", "On Pack-Close write yes when the month is locked and do not edit yellow cells after that; reopening needs a written reason in the action log on the same sheet."),
        ("Checks", "Checks sheet results should be zero, except quality alerts such as unbalanced journals, which must be fixed before any posting."),
        ("Version 4", "Version 4 dated 31/12/2026: working-day calendar with holidays, actual completed day and reviewer, recurring-task rollover in the web app, pack delivery acknowledgement log, flux flag reasons and optional large-amount ceiling."),
        ("Author", "Ahmed Ezzat Ahmed - https://ahmedezzat72.github.io/ - https://github.com/ahmedezzat72"),
    ]

    # ---------------------------------------------------------- 2) إعدادات
    ws = wb.create_sheet("Settings")
    style_sheet(ws, "Settings", [52, 24, 4, 30, 30], landscape=False)
    title_row(ws, 1, "Settings (بيانات SAMPLE التجريبية)", 5)
    settings = [
        (3, "Period name", SEED["period"], None),
        (4, "As-of offset in days after month end (0 = last day)", SEED["asOfDay"], '0'),
        (5, "Flag threshold for account change %", SEED["thresholdPct"], '0'),
        (6, "Materiality amount (EGP)", SEED["materiality"], NUM),
        (7, "Month", date(2026, 12, 1), "mm/yyyy"),
        (10, "Version", "Version 4 dated 31/12/2026", None),
    ]
    for row, label, value, fmt in settings:
        put(ws, row, 1, label, BLUE).font = BOLD
        put(ws, row, 2, value, YELLOW, fmt=fmt, align=CENTER)
    put(ws, 8, 1, "As-of date", BLUE).font = BOLD
    put(ws, 8, 2, f"=EOMONTH($B$7,0)+$B$4", BLUE, fmt=DATEFMT, align=CENTER)
    put(ws, 9, 1, "Last day of month", BLUE).font = BOLD
    put(ws, 9, 2, f"=EOMONTH($B$7,0)", BLUE, fmt=DATEFMT, align=CENTER)
    put(ws, 12, 1, "Note: changing month, as-of, threshold or materiality updates every flag, indicator and due date at once. Dates are DD/MM/YYYY.", BLUE)
    ws.merge_cells("A12:B12")
    extra_settings = [
        (14, "Large-amount ceiling alone (EGP, 0 = off)", 0, NUM),
        (15, "Weekend code for WORKDAY.INTL (0000110 = Fri+Sat)", "0000110", None),
        (16, "Pack delivery target offset (days after month end)", 5, '0'),
    ]
    for row, label, value, fmt in extra_settings:
        put(ws, row, 1, label, BLUE).font = BOLD
        put(ws, row, 2, value, YELLOW, fmt=fmt, align=CENTER)
    put(ws, 17, 1, "WD0 last working day of month", BLUE).font = BOLD
    put(ws, 17, 2, f"=WORKDAY.INTL(EOMONTH($B$7,0)+1,-1,$B$15,{HOLIDAYS})",
        BLUE, fmt=DATEFMT, align=CENTER)
    put(ws, 18, 1, "WD+1 first working day after month end", BLUE).font = BOLD
    put(ws, 18, 2, f"=WORKDAY.INTL($B$17,1,$B$15,{HOLIDAYS})",
        BLUE, fmt=DATEFMT, align=CENTER)
    lists = {
        "D": ("Task statuses", ["لم تبدأ", "قيد التنفيذ", "مكتملة", "متوقفة بسبب عائق"]),
        "E": ("Journal statuses", ["مسودة", "تمت مراجعتها", "تم ترحيلها"]),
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
    ws = wb.create_sheet("Tasks-Calendar")
    style_sheet(ws, "Tasks-Calendar", [9, 38, 15, 17, 13, 16, 18, 9, 26, 24, 11, 12, 13, 28, 28, 16, 16, 11, 13, 13, 16, 16, 16, 18, 14, 12])
    title_row(ws, 1, "Month-end reporting task list (fictional SAMPLE data) - yellow input, blue formulas", 21)
    put(ws, 2, 1, "As-of date:", BLUE).font = BOLD
    put(ws, 2, 2, f"=EOMONTH({MONTH},0)+{ASOF}", BLUE, fmt=DATEFMT, align=CENTER)
    header_row(ws, 3, ["Code", "Task", "Branch", "Owner", "Category",
                       "Due offset (days after month end)", "Status", "Readiness weight",
                       "Blocker", "Evidence required", "Late? (1 = yes)",
                       "Completed weight", "Depends on task", "Next step",
                       "Escalation path", "On critical path?", "Downstream tasks",
                       "Days late", "Evidence received", "Linked evidence", "Due date",
                       "Completed offset", "Completed date", "Reviewer",
                       "Recurring monthly", "On time? (1 = yes)"])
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
        put(ws, i, 21, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$F{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
        done = TASK_DONE.get(seed[0], (None, "")) if seed[0] else (None, "")
        put(ws, i, 22, done[0], YELLOW, fmt='0', align=CENTER)
        put(ws, i, 23, f'=IF(OR($A{i}="",$V{i}=""),"",EOMONTH({MONTH},0)+$V{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
        put(ws, i, 24, done[1] or None, YELLOW)
        put(ws, i, 25, "نعم" if seed[0] else None, YELLOW, align=CENTER)
        put(ws, i, 26, f'=IF(OR($A{i}="",$V{i}=""),"",IF($V{i}<=$F{i},1,0))',
            BLUE, fmt='0', align=CENTER)
    tr = TASKS[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 8, f"=SUM(H{TASKS[0]}:H{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 11, f"=SUM(K{TASKS[0]}:K{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 12, f"=SUM(L{TASKS[0]}:L{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:Z{TASKS[1]}"
    add_validation(ws, f"{SET}!$D$3:$D$6", f"G{TASKS[0]}:G{TASKS[1]}", "Task status")
    add_validation(ws, '"فرع الشمال,فرع الجنوب,فرع الوسط,الإدارة المالية,مجمع الفروع"',
                   f"C{TASKS[0]}:C{TASKS[1]}", "Branch")
    add_validation(ws, '"نعم,لا"', f"P{TASKS[0]}:P{TASKS[1]}", "On the critical path?")
    add_validation(ws, '"نعم,لا"', f"Y{TASKS[0]}:Y{TASKS[1]}", "Recurring monthly?")

    cr = CAL[0] - 2
    title_row(ws, cr, "Branch reporting calendar (fictional SAMPLE data)", 15)
    header_row(ws, cr + 1, ["Code", "Branch", "Report",
                            "Due offset (days after month end)", "Status",
                            "Submitted offset (days after month end)",
                            "On time? (1 = yes)", "Due date", "Submitted date",
                            "", "", "", "", "", ""])
    for i in range(CAL[0], CAL[1] + 1):
        seed = SEED["calendar"][i - CAL[0]] if i - CAL[0] < len(SEED["calendar"]) else [None] * 6
        for col, val in enumerate(seed, 1):
            fmt = '0' if col in (4, 6) else None
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 4, 5, 6) else RIGHT)
        put(ws, i, 7,
            f'=IF($A{i}="","",IF(AND($E{i}="تم التسليم",$F{i}<>"",$F{i}<=$D{i}),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 8, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$D{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
        put(ws, i, 9, f'=IF(OR($A{i}="",$F{i}=""),"",EOMONTH({MONTH},0)+$F{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = CAL[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 7, f"=SUM(G{CAL[0]}:G{CAL[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"لم يبدأ,قيد الإعداد,تم التسليم,متأخر"',
                   f"E{CAL[0]}:E{CAL[1]}", "Report status")

    # ---------------------------------------------------------- 4) قيود وميزان
    ws = wb.create_sheet("Journals-TB")
    style_sheet(ws, "Journals-TB", [9, 11, 34, 15, 13, 13, 11, 12, 14, 15, 15, 12, 14, 13, 24, 14])
    title_row(ws, 1, "Journal readiness status - follow-up only, no posting here (fictional SAMPLE data)", 13)
    header_row(ws, 3, ["Code", "Journal ref", "Journal description", "Branch", "Debit", "Credit",
                       "Debit minus credit", "Balanced? (1 = yes)", "Status",
                       "Preparer", "Reviewer",
                       "Due offset (days after month end)", "Due date"])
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
        put(ws, i, 13, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$L{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = JRN[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 5, f"=SUM(E{JRN[0]}:E{JRN[1]})", BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 6, f"=SUM(F{JRN[0]}:F{JRN[1]})", BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 8, f"=SUM(H{JRN[0]}:H{JRN[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:M{JRN[1]}"
    add_validation(ws, f"{SET}!$E$3:$E$5", f"I{JRN[0]}:I{JRN[1]}", "Journal status")

    cr = TB[0] - 2
    title_row(ws, cr, "Trial-balance movement review - what needs explanation (fictional SAMPLE data)", 17)
    header_row(ws, cr + 1, ["Account", "Scope", "Prior month balance", "Current month balance",
                            "Change amount", "Change %", "Flagged? (1 = yes)",
                            "Explanation needed? (1 = yes)", "Explanation", "Explanation owner",
                            "Explanation due offset", "Explanation status",
                            "Driver amount", "Nature", "Evidence ref",
                            "Explanation quality", "Explanation due date", "Flag reason"])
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
            f'=IF($A{i}="","",IF(OR(AND(ABS($F{i})>={THR}/100,ABS($E{i})>={MAT}),AND({CEIL}>0,ABS($E{i})>={CEIL}),AND($C{i}<>0,$D{i}<>0,SIGN($C{i})<>SIGN($D{i}),ABS($E{i})>={MAT}),AND($C{i}=0,$D{i}<>0,ABS($E{i})>={MAT})),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 8, f'=IF($A{i}="","",IF(AND($G{i}=1,$I{i}=""),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 9, seed[4], YELLOW)
        if seed[0]:
            put(ws, i, 10, "محاسب التقارير", YELLOW)
            put(ws, i, 11, 3, YELLOW, fmt='0', align=CENTER)
            put(ws, i, 12, "تم Explanation" if seed[4] else "بانتظار Explanation", YELLOW, align=CENTER)
        extra = TB_EXTRA.get(i - TB[0], ["", "غير مصنف", ""]) if seed[0] else ["", "", ""]
        put(ws, i, 13, extra[0] or None, YELLOW, fmt=NUM, align=CENTER)
        put(ws, i, 14, extra[1] or None, YELLOW, align=CENTER)
        put(ws, i, 15, extra[2] or None, YELLOW)
        put(ws, i, 16, f'=IF($A{i}="","",IF($G{i}=0,"غير مطلوب",IF($I{i}="","مفقود",IF(AND($M{i}>=ABS($E{i})*0.8,$N{i}<>"غير مصنف",$N{i}<>"",$O{i}<>""),"كامل",IF(OR($M{i}>=ABS($E{i})*0.8,$N{i}<>"غير مصنف",$O{i}<>""),"جزئي","ضعيف")))))',
            BLUE, align=CENTER)
        put(ws, i, 17, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$K{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
        put(ws, i, 18, f'=IF($A{i}="","",IF($G{i}=0,"",IF(AND({CEIL}>0,ABS($E{i})>={CEIL}),"Large amount alone",IF(AND($C{i}<>0,$D{i}<>0,SIGN($C{i})<>SIGN($D{i})),"Sign change",IF($C{i}=0,"From zero","Percent and amount")))))',
            BLUE, align=CENTER)
    tr = TB[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 7, f"=SUM(G{TB[0]}:G{TB[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr, 8, f"=SUM(H{TB[0]}:H{TB[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"غير مصنف,متكرر,مرة واحدة,توقيت"', f"N{TB[0]}:N{TB[1]}", "Nature")

    # ---------------------------------------------------------- 5) Variance-Open-Evidence
    ws = wb.create_sheet("Variance-Open-Evidence")
    style_sheet(ws, "Variance-Open-Evidence", [24, 15, 14, 14, 13, 11, 16, 28, 14, 13, 13, 14, 13, 24, 14])
    title_row(ws, 1, "Large P&L variance explanations (fictional SAMPLE data)", 16)
    header_row(ws, 3, ["Line", "Branch", "Budget", "Actual",
                       "Variance amount", "Variance %", "Explanation owner", "Explanation",
                       "Explanation status", "Explanation needed? (1 = yes)",
                       "Explanation due offset", "Driver amount",
                       "Nature", "Evidence ref", "Explanation quality",
                       "Explanation due date", "Flagged? (1 = yes)", "Flag reason"])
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
        put(ws, i, 17,
            f'=IF($A{i}="","",IF(OR(AND(ABS($F{i})>={THR}/100,ABS($E{i})>={MAT}),AND({CEIL}>0,ABS($E{i})>={CEIL}),AND($C{i}<>0,$D{i}<>0,SIGN($C{i})<>SIGN($D{i}),ABS($E{i})>={MAT}),AND($C{i}=0,$D{i}<>0,ABS($E{i})>={MAT})),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 10,
            f'=IF($A{i}="","",IF(AND($Q{i}=1,$H{i}=""),1,0))',
            BLUE, fmt='0', align=CENTER)
        put(ws, i, 18, f'=IF($A{i}="","",IF($Q{i}=0,"",IF(AND({CEIL}>0,ABS($E{i})>={CEIL}),"Large amount alone",IF(AND($C{i}<>0,$D{i}<>0,SIGN($C{i})<>SIGN($D{i})),"Sign change",IF($C{i}=0,"From zero","Percent and amount")))))',
            BLUE, align=CENTER)
        if seed[0]:
            put(ws, i, 11, 4, YELLOW, fmt='0', align=CENTER)
        extra = PNL_EXTRA.get(i - PNL[0], ["", "غير مصنف", ""]) if seed[0] else ["", "", ""]
        put(ws, i, 12, extra[0] or None, YELLOW, fmt=NUM, align=CENTER)
        put(ws, i, 13, extra[1] or None, YELLOW, align=CENTER)
        put(ws, i, 14, extra[2] or None, YELLOW)
        put(ws, i, 15, f'=IF($A{i}="","",IF($Q{i}=0,"غير مطلوب",IF($H{i}="","مفقود",IF(AND($L{i}>=ABS($E{i})*0.8,$M{i}<>"غير مصنف",$M{i}<>"",$N{i}<>""),"كامل",IF(OR($L{i}>=ABS($E{i})*0.8,$M{i}<>"غير مصنف",$N{i}<>""),"جزئي","ضعيف")))))',
            BLUE, align=CENTER)
        put(ws, i, 16, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$K{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = PNL[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 10, f"=SUM(J{PNL[0]}:J{PNL[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:P{PNL[1]}"
    add_validation(ws, '"بانتظار Explanation,قيد الكتابة,تم Explanation,تمت مراجعة Explanation"', f"I{PNL[0]}:I{PNL[1]}", "Explanation status")
    add_validation(ws, '"غير مصنف,متكرر,مرة واحدة,توقيت"', f"M{PNL[0]}:M{PNL[1]}", "Nature")

    cr = OPEN[0] - 2
    title_row(ws, cr, "Open items: accruals, prepayments and pending items (fictional SAMPLE data)", 15)
    header_row(ws, cr + 1, ["Code", "Type", "Item description", "Branch", "Amount (EGP)",
                            "Owner", "Due offset (days after month end)", "Status",
                            "Age (days)", "Late? (1 = yes)",
                            "Age bucket", "Follow-up and escalation",
                            "Carry-forward decision",
                            "Carry-forward reason", "Due date"])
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
        put(ws, i, 12, f'=IF($A{i}="","",IF($H{i}="مغلق","مغلق",IF(OR($I{i}>90,AND($I{i}>60,$E{i}>={MAT})),"تصعيد للمدير المالي",IF(OR($I{i}>60,AND($I{i}>30,$E{i}>={MAT})),"تصعيد لمسؤول أعلى",IF($I{i}>30,"متابعة موثقة بسبب","متابعة عادية")))))',
            BLUE, align=CENTER)
        extra = OPEN_EXTRA.get(seed[0], ["", ""]) if seed[0] else ["", ""]
        put(ws, i, 13, extra[0] or None, YELLOW, align=CENTER)
        put(ws, i, 14, extra[1] or None, YELLOW)
        put(ws, i, 15, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$G{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = OPEN[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 5, f'=SUMIFS(E{OPEN[0]}:E{OPEN[1]},H{OPEN[0]}:H{OPEN[1]},"<>مغلق",A{OPEN[0]}:A{OPEN[1]},"<>")',
        BLUE, fmt=NUM).font = BOLD
    put(ws, tr, 10, f"=SUM(J{OPEN[0]}:J{OPEN[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"مستحق,مقدم,معلق"', f"B{OPEN[0]}:B{OPEN[1]}", "Item type")
    add_validation(ws, '"مفتوح,قيد المتابعة,مغلق"', f"H{OPEN[0]}:H{OPEN[1]}", "Item status")
    add_validation(ws, '"غير محدد,يحل هذا الشهر,منقول إلى الشهر التالي,مغلق"', f"M{OPEN[0]}:M{OPEN[1]}", "Carry-forward decision")

    cr = EV[0] - 2
    title_row(ws, cr, "Evidence and document list (fictional SAMPLE data)", 10)
    header_row(ws, cr + 1, ["Code", "Document", "Branch", "Status", "Owner", "Linked task",
                            "", "", "", ""])
    for i in range(EV[0], EV[1] + 1):
        seed = SEED["evidence"][i - EV[0]] if i - EV[0] < len(SEED["evidence"]) else [None] * 6
        for col, val in enumerate(seed, 1):
            put(ws, i, col, val, YELLOW,
                align=CENTER if col in (1, 4, 6) else RIGHT)
    add_validation(ws, '"مستلم,ناقص,قيد المراجعة"', f"D{EV[0]}:D{EV[1]}", "Evidence status")

    # ---------------------------------------------------------- 6) Schedules
    ws = wb.create_sheet("Schedules")
    style_sheet(ws, "Schedules",
                [9, 11, 26, 15, 16, 14, 12, 13, 13, 14, 12, 13, 11, 14, 13, 20, 18])
    title_row(ws, 1, "Accrual, prepaid and depreciation schedules (fictional SAMPLE data) - closing = opening + additions - recognised", 18)
    header_row(ws, 3, ["Code", "Type", "Schedule name", "Branch", "Owner",
                       "Opening balance", "Additions", "Monthly amount",
                       "Recognised this month", "Closing balance",
                       "Months left (approx)", "Status",
                       "Due offset (days after month end)", "Schedule rollforward check",
                       "Risk tier", "Certification status", "Certifier", "Due date"])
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
        put(ws, i, 18, f'=IF($A{i}="","",EOMONTH({MONTH},0)+$M{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = SCHED[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    for col in (6, 7, 9, 10, 14):
        letter = get_column_letter(col)
        put(ws, tr, col, f"=SUM({letter}{SCHED[0]}:{letter}{SCHED[1]})",
            BLUE, fmt=NUM).font = BOLD
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:R{SCHED[1]}"
    add_validation(ws, '"مستحق,مقدم,إهلاك"', f"B{SCHED[0]}:B{SCHED[1]}", "Schedule type")
    add_validation(ws, '"لم يبدأ,قيد التنفيذ,تم الاعتراف,مكتمل"',
                   f"L{SCHED[0]}:L{SCHED[1]}", "Schedule status")
    add_validation(ws, '"عالية,متوسطة,منخفضة"', f"O{SCHED[0]}:O{SCHED[1]}", "Risk tier")
    add_validation(ws, '"غير معتمد,معتمد,معتمد مع بنود منقولة,موقوف الاعتماد"', f"P{SCHED[0]}:P{SCHED[1]}", "Certification status")

    # ---------------------------------------------------------- 7) Pack-Close
    ws = wb.create_sheet("Pack-Close")
    style_sheet(ws, "Pack-Close", [38, 12, 14, 44], landscape=False)
    title_row(ws, 1, "Pack readiness score and month lock (fictional SAMPLE data) - Version 4 dated 31/12/2026", 4)
    header_row(ws, 3, ["Pack score component", "Weight of 100", "Percent", "Note"])
    t, c = TASKS, CAL
    pnl_flagged = f"SUM({S_PNL}!Q{PNL[0]}:Q{PNL[1]})"
    components = [
        ("Completed tasks by weight", 30,
         f'=IF(SUM({S_TASKS}!H{t[0]}:H{t[1]})=0,0,SUM({S_TASKS}!L{t[0]}:L{t[1]})/SUM({S_TASKS}!H{t[0]}:H{t[1]}))'),
        ("Branch reports submitted", 15,
         f'=IF(COUNTA({S_TASKS}!A{c[0]}:A{c[1]})=0,0,COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")/COUNTA({S_TASKS}!A{c[0]}:A{c[1]}))'),
        ("Journals reviewed or posted", 15,
         f'=IF(COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})=0,0,(COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تم ترحيلها"))/COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]}))'),
        ("Flagged TB movements explained", 10,
         f'=IF(COUNTA({S_JRN}!A{TB[0]}:A{TB[1]})=0,0,IF(SUM({S_JRN}!G{TB[0]}:G{TB[1]})=0,1,(SUM({S_JRN}!G{TB[0]}:G{TB[1]})-SUM({S_JRN}!H{TB[0]}:H{TB[1]}))/SUM({S_JRN}!G{TB[0]}:G{TB[1]})))'),
        ("Flagged P&L variances explained", 10,
         f'=IF(COUNTA({S_PNL}!A{PNL[0]}:A{PNL[1]})=0,0,IF({pnl_flagged}=0,1,({pnl_flagged}-SUM({S_PNL}!J{PNL[0]}:J{PNL[1]}))/{pnl_flagged}))'),
        ("Evidence received", 10,
         f'=IF(COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})=0,0,COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")/COUNTA({S_PNL}!A{EV[0]}:A{EV[1]}))'),
        ("Schedules recognised", 10,
         f"=IF(COUNTA('Schedules'!A{SCHED[0]}:A{SCHED[1]})=0,0,(COUNTIF('Schedules'!L{SCHED[0]}:L{SCHED[1]},\"تم الاعتراف\")+COUNTIF('Schedules'!L{SCHED[0]}:L{SCHED[1]},\"مكتمل\"))/COUNTA('Schedules'!A{SCHED[0]}:A{SCHED[1]}))"),
    ]
    for i, (label, weight, formula) in enumerate(components):
        r = 4 + i
        put(ws, r, 1, label, BLUE).font = BOLD
        put(ws, r, 2, weight, YELLOW, fmt='0', align=CENTER)
        put(ws, r, 3, formula, BLUE, fmt=PCT, align=CENTER).font = BOLD
        put(ws, r, 4, "", PatternFill("solid", fgColor="FFFFFF"))
    put(ws, 11, 1, "Pack readiness score", BLUE).font = BOLD
    put(ws, 11, 2, "=SUM(B4:B10)", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 11, 3, "=SUMPRODUCT(B4:B10,C4:C10)/100", BLUE, fmt=PCT, align=CENTER).font = BOLD
    put(ws, 11, 4, "Weights must total 100", PatternFill("solid", fgColor="FFFFFF"))
    title_row(ws, 13, "What blocks sending the pack (live formula counts)", 4)
    blockers = [
        ("Tasks stopped by a blocker", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"متوقفة بسبب عائق")'),
        ("Tasks late", f"=SUM({S_TASKS}!K{t[0]}:K{t[1]})"),
        ("Branch reports not submitted",
         f'=COUNTA({S_TASKS}!A{c[0]}:A{c[1]})-COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")'),
        ("Unbalanced journals",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})'),
        ("TB movements without explanation", f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})"),
        ("P&L variances without explanation", f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})"),
        ("Evidence missing", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")'),
        ("Schedules not yet recognised",
         f'=COUNTA(\'Schedules\'!A{SCHED[0]}:A{SCHED[1]})-COUNTIF(\'Schedules\'!L{SCHED[0]}:L{SCHED[1]},"تم الاعتراف")-COUNTIF(\'Schedules\'!L{SCHED[0]}:L{SCHED[1]},"مكتمل")'),
        ("Open items late", f"=SUM({S_PNL}!J{OPEN[0]}:J{OPEN[1]})"),
    ]
    for i, (label, formula) in enumerate(blockers):
        r = 14 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 3, formula, BLUE, fmt='0', align=CENTER).font = BOLD
    lr = 14 + len(blockers) + 1
    title_row(ws, lr, "Month lock and action log", 4)
    put(ws, lr + 1, 1, "Month", BLUE).font = BOLD
    put(ws, lr + 1, 2, f"={SET}!$B$7", BLUE, fmt="mm/yyyy", align=CENTER)
    put(ws, lr + 2, 1, "Month locked? (yes/no in Arabic values)", BLUE).font = BOLD
    put(ws, lr + 2, 2, "لا", YELLOW, align=CENTER)
    put(ws, lr + 3, 1, "Reopen reason (written)", BLUE).font = BOLD
    put(ws, lr + 3, 2, None, YELLOW)
    ws.merge_cells(start_row=lr + 3, start_column=2, end_row=lr + 3, end_column=4)
    put(ws, lr + 4, 1, "Version", BLUE).font = BOLD
    put(ws, lr + 4, 2, "Version 4 dated 31/12/2026", BLUE, align=CENTER)
    header_row(ws, lr + 6, ["Date and time", "Action", "Month", "Detail or reason"])
    for i in range(10):
        r = lr + 7 + i
        for col in range(1, 5):
            put(ws, r, col, None, YELLOW)
    add_validation(ws, '"نعم,لا"', f"B{lr + 2}", "Month locked?")
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 8) Gate
    ws = wb.create_sheet("Gate")
    style_sheet(ws, "Gate", [46, 18, 52], landscape=False)
    title_row(ws, 1, "Ready-to-send pack decision (fictional SAMPLE data) - Version 4", 3)
    header_row(ws, 3, ["What blocks sending the pack", "Count", "Note"])
    gate_rows = [
        ("Critical-path tasks stopped by a blocker", f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"متوقفة بسبب عائق")', "Mark critical-path tasks yes on Tasks-Calendar"),
        ("Critical-path tasks late", f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!K{TASKS[0]}:K{TASKS[1]},1)', ""),
        ("Completed tasks with incomplete evidence", f'=SUMPRODUCT(({S_TASKS}!G{TASKS[0]}:G{TASKS[1]}="مكتملة")*({S_TASKS}!T{TASKS[0]}:T{TASKS[1]}>0)*({S_TASKS}!S{TASKS[0]}:S{TASKS[1]}<{S_TASKS}!T{TASKS[0]}:T{TASKS[1]}))', ""),
        ("Unbalanced journals", f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})', ""),
        ("Weak or missing TB explanations", f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"مفقود")+COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"ضعيف")', "Explanation quality"),
        ("Weak or missing P&L explanations", f'=COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"مفقود")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"ضعيف")', ""),
        ("High-risk schedules uncertified or certification stopped", f'=COUNTIFS(\'Schedules\'!O{SCHED[0]}:O{SCHED[1]},"عالية",\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"غير معتمد")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"موقوف الاعتماد")', "Certifier is not the schedule owner"),
        ("Open items aged over 90 days", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">90",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")', ""),
        ("Open items aged over 60 days with no carry decision", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">60",{S_PNL}!I{OPEN[0]}:I{OPEN[1]},"<=90",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق",{S_PNL}!M{OPEN[0]}:M{OPEN[1]},"غير محدد")', ""),
        ("Carried items without a written reason", f'=COUNTIFS({S_PNL}!M{OPEN[0]}:M{OPEN[1]},"منقول إلى الشهر التالي",{S_PNL}!N{OPEN[0]}:N{OPEN[1]},"")', "Item keeps its original age"),
        ("Branch reports past due and not submitted", f'=COUNTIFS({S_TASKS}!E{CAL[0]}:E{CAL[1]},"<>تم التسليم",{S_TASKS}!A{CAL[0]}:A{CAL[1]},"<>",{S_TASKS}!D{CAL[0]}:D{CAL[1]},"<"&{ASOF})', ""),
    ]
    for i, (label, formula, note) in enumerate(gate_rows):
        r = 5 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 2, formula, BLUE, fmt='0', align=CENTER).font = BOLD
        put(ws, r, 3, note, PatternFill("solid", fgColor="FFFFFF"))
    put(ws, 4, 1, "Total pack blockers", BLUE).font = BOLD
    put(ws, 4, 2, f"=SUM(B5:B{4 + len(gate_rows)})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 4, 3, '=IF(B4=0,"Ready to send","Not ready to send")', BLUE, align=CENTER).font = BOLD
    gr = 6 + len(gate_rows)
    put(ws, gr, 1, "Critical-path tasks completed of total", BLUE).font = BOLD
    put(ws, gr, 2, f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"مكتملة")&" / "&COUNTIF({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم")', BLUE, align=CENTER)
    put(ws, gr + 1, 1, "Schedules certified of total", BLUE).font = BOLD
    put(ws, gr + 1, 2, f'=(COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود منقولة"))&" / "&COUNTA(\'Schedules\'!A{SCHED[0]}:A{SCHED[1]})', BLUE, align=CENTER)
    put(ws, gr + 2, 1, "Complete-quality explanations", BLUE).font = BOLD
    put(ws, gr + 2, 2, f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"كامل")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"كامل")', BLUE, fmt='0', align=CENTER)
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 9) Working-Calendar
    ws = wb.create_sheet("Working-Calendar")
    style_sheet(ws, "Working-Calendar", [14, 16, 16, 14, 14, 18, 30], landscape=False)
    title_row(ws, 1, "Working-day calendar WD-2 to WD+10 (fictional SAMPLE data) - Version 4", 7)
    header_row(ws, 3, ["WD offset", "WD label", "Actual date", "Weekday",
                       "Tasks due", "Done", "Branch reports due"])
    for i, off in enumerate(range(-2, 11)):
        r = 4 + i
        put(ws, r, 1, off, YELLOW, fmt='0', align=CENTER)
        put(ws, r, 2, f'=IF($A{r}=0,"WD0",IF($A{r}>0,"WD+"&$A{r},"WD"&$A{r}))',
            BLUE, align=CENTER).font = BOLD
        put(ws, r, 3, f"=WORKDAY.INTL({SET}!$B$17,$A{r},{WEEKEND},{HOLIDAYS})",
            BLUE, fmt=DATEFMT, align=CENTER)
        put(ws, r, 4, f'=TEXT($C{r},"dddd")', BLUE, align=CENTER)
        put(ws, r, 5, f"=COUNTIF({S_TASKS}!F{TASKS[0]}:F{TASKS[1]},$A{r})",
            BLUE, fmt='0', align=CENTER)
        put(ws, r, 6, f'=COUNTIFS({S_TASKS}!F{TASKS[0]}:F{TASKS[1]},$A{r},{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"مكتملة")',
            BLUE, fmt='0', align=CENTER)
        put(ws, r, 7, f"=COUNTIF({S_TASKS}!D{CAL[0]}:D{CAL[1]},$A{r})",
            BLUE, fmt='0', align=CENTER)
    put(ws, 18, 1, "Tasks in WD rows", BLUE).font = BOLD
    put(ws, 18, 5, "=SUM(E4:E16)", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 19, 1, "Completed on time", BLUE).font = BOLD
    put(ws, 19, 5, f"=SUM({S_TASKS}!Z{TASKS[0]}:Z{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, 20, 1, "Completed with known day", BLUE).font = BOLD
    put(ws, 20, 5, f"=COUNT({S_TASKS}!V{TASKS[0]}:V{TASKS[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    title_row(ws, 22, "Declared holidays (yellow input, dates DD/MM/YYYY)", 7)
    # holiday inputs live in B23:B42, referenced by WORKDAY.INTL above
    for r in range(23, 43):
        put(ws, r, 1, "H01" if r == 23 else None, YELLOW, align=CENTER)
        put(ws, r, 2, date(2027, 1, 1) if r == 23 else None, YELLOW, fmt=DATEFMT, align=CENTER)
        put(ws, r, 3, "اجازة بداية السنة (SAMPLE)" if r == 23 else None, YELLOW)
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 10) Deliveries
    ws = wb.create_sheet("Deliveries")
    style_sheet(ws, "Deliveries", [9, 20, 16, 16, 34, 12, 16, 20, 12, 16, 26])
    title_row(ws, 1, "Pack delivery log and recipient acknowledgement (fictional SAMPLE data) - Version 4", 11)
    header_row(ws, 3, ["Code", "Recipient", "Branch / party", "Channel", "Contents",
                       "Sent offset", "Sent date", "Acknowledgement status",
                       "Ack offset", "Ack date", "Notes"])
    for i in range(DELIV[0], DELIV[1] + 1):
        seed = DELIVERIES_SEED[i - DELIV[0]] if i - DELIV[0] < len(DELIVERIES_SEED) else [None] * 9
        vals = [seed[0], seed[1], seed[2], seed[3], seed[4], seed[5], None,
                seed[6], seed[7], None, seed[8]]
        for col, val in enumerate(vals, 1):
            if col in (7, 10):
                continue
            fmt = '0' if col in (6, 9) else None
            put(ws, i, col, val, YELLOW, fmt=fmt,
                align=CENTER if col in (1, 6, 8, 9) else RIGHT)
        put(ws, i, 7, f'=IF(OR($A{i}="",$F{i}=""),"",EOMONTH({MONTH},0)+$F{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
        put(ws, i, 10, f'=IF(OR($A{i}="",$I{i}=""),"",EOMONTH({MONTH},0)+$I{i})',
            BLUE, fmt=DATEFMT, align=CENTER)
    tr = DELIV[1] + 1
    put(ws, tr, 1, "Total", BLUE).font = BOLD
    put(ws, tr, 2, f"=COUNTA(A{DELIV[0]}:A{DELIV[1]})", BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr + 1, 1, "Acknowledged", BLUE).font = BOLD
    put(ws, tr + 1, 2, f'=COUNTIF(H{DELIV[0]}:H{DELIV[1]},"تم الاعتماد")',
        BLUE, fmt='0', align=CENTER).font = BOLD
    put(ws, tr + 2, 1, "Awaiting acknowledgement", BLUE).font = BOLD
    put(ws, tr + 2, 2, f'=COUNTIF(H{DELIV[0]}:H{DELIV[1]},"بانتظار الاعتماد")',
        BLUE, fmt='0', align=CENTER).font = BOLD
    add_validation(ws, '"بانتظار الاعتماد,تم الاعتماد,اعتراض من المستلم"',
                   f"H{DELIV[0]}:H{DELIV[1]}", "Acknowledgement status")
    ws.freeze_panes = "A4"
    ws.auto_filter.ref = f"A3:K{DELIV[1]}"

    # ---------------------------------------------------------- 11) Summary
    ws = wb.create_sheet("Summary")
    style_sheet(ws, "Summary", [44, 20, 44], landscape=False)
    title_row(ws, 1, "Month-End Reporting Dashboard indicators (fictional SAMPLE data)", 3)
    t, c = TASKS, CAL
    kpis = [
        ("Period name", f"={SET}!$B$3", None, "From Settings"),
        ("Month", f"={SET}!$B$7", "mm/yyyy", "From Settings"),
        ("As-of date", f"=EOMONTH({MONTH},0)+{ASOF}", DATEFMT, "Day lateness is judged at"),
        ("Reporting readiness by task weight",
         f'=IF(SUM({S_TASKS}!H{t[0]}:H{t[1]})=0,0,SUM({S_TASKS}!L{t[0]}:L{t[1]})/SUM({S_TASKS}!H{t[0]}:H{t[1]}))',
         PCT, "Completed weight divided by total weight"),
        ("Total tasks", f'=COUNTA({S_TASKS}!A{t[0]}:A{t[1]})', '0', ""),
        ("Tasks completed", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"مكتملة")', '0', ""),
        ("Tasks late", f"=SUM({S_TASKS}!K{t[0]}:K{t[1]})", '0', "Due before as-of and not complete"),
        ("Tasks stopped by a blocker", f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"متوقفة بسبب عائق")', '0', ""),
        ("Branch reports submitted",
         f'=COUNTIF({S_TASKS}!E{c[0]}:E{c[1]},"تم التسليم")', '0', ""),
        ("Branch reports on time %",
         f'=IF(COUNTA({S_TASKS}!A{c[0]}:A{c[1]})=0,0,SUM({S_TASKS}!G{c[0]}:G{c[1]})/COUNTA({S_TASKS}!A{c[0]}:A{c[1]}))',
         PCT, "On-time reports divided by required reports"),
        ("Journals posted", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تم ترحيلها")', '0', "Status follow-up only, no posting here"),
        ("Journals reviewed", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")', '0', ""),
        ("Journals draft", f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مسودة")', '0', ""),
        ("Unbalanced journals",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})', '0',
         "Fix before any posting"),
        ("TB movements flagged", f"=SUM({S_JRN}!G{TB[0]}:G{TB[1]})", '0', "Passed percent and amount thresholds"),
        ("TB movements without explanation", f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})", '0', ""),
        ("P&L variances without explanation", f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})", '0', ""),
        ("Open items total (EGP)",
         f'=SUMIFS({S_PNL}!E{OPEN[0]}:E{OPEN[1]},{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق",{S_PNL}!A{OPEN[0]}:A{OPEN[1]},"<>")',
         NUM, "Excludes closed items"),
        ("Open items late", f"=SUM({S_PNL}!J{OPEN[0]}:J{OPEN[1]})", '0', ""),
        ("Evidence received", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")', '0', ""),
        ("Evidence missing", f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")', '0', ""),
        ("Total evidence", f'=COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})', '0', ""),
        ("Pack readiness score", "='Pack-Close'!C11", PCT,
         "Components and weights on Pack-Close"),
        ("Schedules closing balance (EGP)",
         f"=SUM('Schedules'!J{SCHED[0]}:J{SCHED[1]})", NUM,
         "Opening + additions - recognised"),
        ("Schedules recognised",
         f'=COUNTIF(\'Schedules\'!L{SCHED[0]}:L{SCHED[1]},"تم الاعتراف")+COUNTIF(\'Schedules\'!L{SCHED[0]}:L{SCHED[1]},"مكتمل")',
         '0', ""),
        ("Gate", "='Gate'!C4", None, "Binary decision, separate from weighted score"),
        ("Pack blockers", "='Gate'!B4", '0', ""),
        ("Schedules certified", f'=COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود منقولة")', '0', ""),
        ("Complete-quality explanations", f'=COUNTIF({S_JRN}!P{TB[0]}:P{TB[1]},"كامل")+COUNTIF({S_PNL}!O{PNL[0]}:O{PNL[1]},"كامل")', '0', ""),
        ("Open items aged over 60 days", f'=COUNTIFS({S_PNL}!I{OPEN[0]}:I{OPEN[1]},">60",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")', '0', ""),
        ("Items carried to next month", f'=COUNTIF({S_PNL}!M{OPEN[0]}:M{OPEN[1]},"منقول إلى الشهر التالي")', '0', ""),
        ("Tasks completed on time",
         f"=SUM({S_TASKS}!Z{TASKS[0]}:Z{TASKS[1]})", '0', "Of completed tasks with a known completed day"),
        ("Completed tasks with known day",
         f"=COUNT({S_TASKS}!V{TASKS[0]}:V{TASKS[1]})", '0', ""),
        ("WD+1 first working day after month end", f"={SET}!$B$18", DATEFMT,
         "Skips weekend code and declared holidays"),
        ("Pack deliveries acknowledged",
         f"=COUNTIF('Deliveries'!H{DELIV[0]}:H{DELIV[1]},\"تم الاعتماد\")", '0', ""),
        ("Pack deliveries awaiting acknowledgement",
         f"=COUNTIF('Deliveries'!H{DELIV[0]}:H{DELIV[1]},\"بانتظار الاعتماد\")", '0', ""),
        ("Version", "Version 4 dated 31/12/2026", None, ""),
    ]
    header_row(ws, 3, ["Indicator", "Value", "Note"])
    for i, (label, formula, fmt, note) in enumerate(kpis):
        r = 4 + i
        put(ws, r, 1, label, BLUE).font = BOLD
        put(ws, r, 2, formula, BLUE, fmt=fmt, align=CENTER).font = BOLD
        put(ws, r, 3, note, PatternFill("solid", fgColor="FFFFFF"))
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 9) Checks
    ws = wb.create_sheet("Checks")
    style_sheet(ws, "Checks", [52, 18, 18, 20], landscape=False)
    title_row(ws, 1, "Checks — يجب أن تكون نتيجة كل فحص صفرا (بيانات SAMPLE التجريبية)", 4)
    header_row(ws, 3, ["Check", "Value", "Expected", "Status"])
    t = TASKS
    checks = [
        ("Task status counts minus total tasks",
         f'=COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"لم تبدأ")+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"قيد التنفيذ")'
         f'+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"مكتملة")+COUNTIF({S_TASKS}!G{t[0]}:G{t[1]},"متوقفة بسبب عائق")'
         f'-COUNTA({S_TASKS}!A{t[0]}:A{t[1]})'),
        ("Posted + reviewed + draft journals minus total journals",
         f'=COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تم ترحيلها")+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"تمت مراجعتها")'
         f'+COUNTIF({S_JRN}!I{JRN[0]}:I{JRN[1]},"مسودة")-COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})'),
        ("Total task weight minus completed and not-completed weight",
         f'=SUM({S_TASKS}!H{t[0]}:H{t[1]})-SUM({S_TASKS}!L{t[0]}:L{t[1]})'
         f'-SUMPRODUCT(({S_TASKS}!G{t[0]}:G{t[1]}<>"مكتملة")*{S_TASKS}!H{t[0]}:H{t[1]})'),
        ("Evidence status counts minus total evidence",
         f'=COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"مستلم")+COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"ناقص")'
         f'+COUNTIF({S_PNL}!D{EV[0]}:D{EV[1]},"قيد المراجعة")-COUNTA({S_PNL}!A{EV[0]}:A{EV[1]})'),
        ("Unbalanced journals, must be zero before posting",
         f'=COUNTA({S_JRN}!A{JRN[0]}:A{JRN[1]})-SUM({S_JRN}!H{JRN[0]}:H{JRN[1]})'),
        ("Stopped tasks without a written blocker (quality alert)",
         f'=COUNTIFS({S_TASKS}!G{t[0]}:G{t[1]},"متوقفة بسبب عائق",{S_TASKS}!I{t[0]}:I{t[1]},"")'),
        ("TB movements without explanation (quality alert)",
         f"=SUM({S_JRN}!H{TB[0]}:H{TB[1]})"),
        ("P&L variances without explanation (quality alert)",
         f"=SUM({S_PNL}!J{PNL[0]}:J{PNL[1]})"),
        ("Schedules: recognised + closing - opening - additions",
         f"=SUM('Schedules'!N{SCHED[0]}:N{SCHED[1]})"),
        ("Pack component weights minus 100",
         "='Pack-Close'!B11-100"),
        ("Schedule certification counts minus total schedules",
         f'=COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"غير معتمد")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"معتمد مع بنود منقولة")+COUNTIF(\'Schedules\'!P{SCHED[0]}:P{SCHED[1]},"موقوف الاعتماد")-COUNTA(\'Schedules\'!A{SCHED[0]}:A{SCHED[1]})'),
        ("Open item age buckets minus open item count",
         f'=COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"0-30")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"31-60")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"61-90")+COUNTIF({S_PNL}!K{OPEN[0]}:K{OPEN[1]},"فوق 90")-COUNTIFS({S_PNL}!A{OPEN[0]}:A{OPEN[1]},"<>",{S_PNL}!H{OPEN[0]}:H{OPEN[1]},"<>مغلق")'),
        ("Critical completed + not completed minus critical total",
         f'=COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"مكتملة")+COUNTIFS({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم",{S_TASKS}!G{TASKS[0]}:G{TASKS[1]},"<>مكتملة")-COUNTIF({S_TASKS}!P{TASKS[0]}:P{TASKS[1]},"نعم")'),
        ("Working-calendar task count minus total tasks",
         f"='Working-Calendar'!E18-COUNTA({S_TASKS}!A{TASKS[0]}:A{TASKS[1]})"),
        ("On-time + late + unknown completed minus completed tasks",
         f"=SUM({S_TASKS}!Z{TASKS[0]}:Z{TASKS[1]})+(COUNT({S_TASKS}!V{TASKS[0]}:V{TASKS[1]})-SUM({S_TASKS}!Z{TASKS[0]}:Z{TASKS[1]}))+(COUNTIF({S_TASKS}!G{TASKS[0]}:G{TASKS[1]},\"مكتملة\")-COUNT({S_TASKS}!V{TASKS[0]}:V{TASKS[1]}))-COUNTIF({S_TASKS}!G{TASKS[0]}:G{TASKS[1]},\"مكتملة\")"),
        ("Delivery acknowledgement counts minus total deliveries",
         f"=COUNTIF('Deliveries'!H{DELIV[0]}:H{DELIV[1]},\"تم الاعتماد\")+COUNTIF('Deliveries'!H{DELIV[0]}:H{DELIV[1]},\"بانتظار الاعتماد\")+COUNTIF('Deliveries'!H{DELIV[0]}:H{DELIV[1]},\"اعتراض من المستلم\")-COUNTA('Deliveries'!A{DELIV[0]}:A{DELIV[1]})"),
    ]
    for i, (label, formula) in enumerate(checks):
        r = 4 + i
        put(ws, r, 1, label, BLUE)
        put(ws, r, 2, formula, BLUE, fmt='0', align=CENTER).font = BOLD
        put(ws, r, 3, 0, YELLOW, fmt='0', align=CENTER)
        put(ws, r, 4, f'=IF($B{r}=$C{r},"OK","Needs review")', BLUE, align=CENTER)
    put(ws, 4 + len(checks) + 1, 1,
        "Note: the first checks are zero by construction; quality alerts reach "
        "zero by completing explanations, writing blockers and fixing unbalanced journals.", BLUE)
    ws.merge_cells(start_row=4 + len(checks) + 1, start_column=1,
                   end_row=4 + len(checks) + 1, end_column=4)
    ws.freeze_panes = "A4"

    # ---------------------------------------------------------- 11) شرح اخيرا
    ws = wb.create_sheet("Guide")
    style_sheet(ws, "Guide", [28, 95], landscape=False)
    title_row(ws, 1, "لوحة متابعة تقارير نهاية الشهر — Guide (بيانات SAMPLE التجريبية)", 2)
    r = 3
    for k, v in lines:
        put(ws, r, 1, k, BLUE, align=RIGHT).font = BOLD
        c = put(ws, r, 2, v, PatternFill("solid", fgColor="FFFFFF"))
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = 42
        r += 1
    ws.freeze_panes = "A3"
    for sheet in wb.worksheets:
        if sheet.title == "Home":
            continue
        for col in range(1, 21):
            cell = sheet.cell(row=2, column=col)
            if cell.value in (None, ""):
                cell.value = "Home"
                cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'Home'!A1")
                cell.font = Font(name="Tajawal", bold=True, color="17505A", underline="single")
                cell.alignment = CENTER
                break
    wb.active = wb["Home"]
    wb.save(OUT)
    print(f"saved {OUT}")


if __name__ == "__main__":
    build()
