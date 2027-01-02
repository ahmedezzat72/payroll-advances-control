#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PayrollDesk v6 — Payroll, Advances & Deductions Control (real-use, SAMPLE seed)
Standalone openpyxl builder for payroll-advances-control.xlsx

Usage:  python3 build_workbook.py [output.xlsx]

Design: Ahmed Ezzat Ahmed (accountant). All names/figures are fictional
SAMPLE data. Editable assumptions only — this workbook does NOT calculate
statutory taxes, social insurance, or any legal payroll obligations.
Verify with your payroll/tax advisor before any real payment.
Yellow = input, Blue = formula. No macros, no external links.
"""
import sys
from copy import copy

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

OUT = sys.argv[1] if len(sys.argv) > 1 else "payroll-advances-control.xlsx"

# ---------------------------------------------------------------- SAMPLE seed
# (code, name, branch, department, job, base, work_days, bonus, overtime, bank, account)
EMPLOYEES = [
    ("E01", "كريم سامي", "الفرع الرئيسي", "التشغيل", "مشرف تشغيل", 14000, 30, 1000, 600, "بنك SAMPLE", "EG00SAMPLE0001"),
    ("E02", "منى خالد", "الفرع الرئيسي", "المبيعات", "مسؤول مبيعات", 11000, 28, 1500, 0, "بنك SAMPLE", "EG00SAMPLE0002"),
    ("E03", "عمر فاروق", "الفرع الرئيسي", "الإدارة", "محاسب مساعد", 12000, 30, 0, 400, "بنك SAMPLE", "EG00SAMPLE0003"),
    ("E04", "سارة نبيل", "الفرع الرئيسي", "الخدمات المساندة", "مسؤول خدمة عملاء", 9000, 26, 500, 300, "بنك SAMPLE", "EG00SAMPLE0004"),
    ("E05", "يوسف عادل", "فرع الشمال", "التشغيل", "فني تشغيل", 10000, 30, 800, 900, "بنك SAMPLE", "EG00SAMPLE0005"),
    ("E06", "هبة مصطفى", "فرع الشمال", "المبيعات", "مسؤول مبيعات", 10500, 29, 1200, 0, "بنك SAMPLE", "EG00SAMPLE0006"),
    ("E07", "طارق حسن", "فرع الشمال", "التشغيل", "عامل تشغيل", 7500, 24, 0, 500, "", ""),
    ("E08", "ندى وليد", "فرع الشمال", "الإدارة", "إداري", 9500, 30, 600, 0, "بنك SAMPLE", "EG00SAMPLE0008"),
    ("E09", "محمود رجب", "فرع الجنوب", "التشغيل", "مشرف وردية", 13000, 30, 1000, 700, "بنك SAMPLE", "EG00SAMPLE0009"),
    ("E10", "ريم أشرف", "فرع الجنوب", "المبيعات", "مسؤول مبيعات", 10800, 27, 900, 200, "بنك SAMPLE", "EG00SAMPLE0010"),
    ("E11", "خالد منصور", "فرع الجنوب", "الخدمات المساندة", "أمين مخزن", 8500, 30, 0, 350, "بنك SAMPLE", "EG00SAMPLE0011"),
    ("E12", "دينا سمير", "فرع الجنوب", "الإدارة", "مسؤول موارد بشرية مساعد", 11500, 25, 700, 0, "", ""),
]
# (date, employee_code, type_ar, amount, branch_taken, note)
# type_ar: سلفة / خصم / سلفة مرحلة  (carried-over advance from a previous month)
ENTRIES = [
    ("2026-12-05", "E01", "سلفة", 4000, "الفرع الرئيسي", "سلفة شهرية SAMPLE"),
    ("2026-12-07", "E02", "سلفة", 3000, "فرع الشمال", "سلفة من فرع آخر SAMPLE"),
    ("2026-12-10", "E03", "خصم", 250, "الفرع الرئيسي", "خصم إداري SAMPLE"),
    ("2026-12-01", "E04", "سلفة مرحلة", 1200, "الفرع الرئيسي", "سلفة مرحلة من شهر سابق SAMPLE"),
    ("2026-12-06", "E05", "سلفة", 3500, "فرع الشمال", "سلفة SAMPLE"),
    ("2026-12-08", "E06", "سلفة", 2000, "فرع الجنوب", "سلفة من فرع آخر SAMPLE"),
    ("2026-12-04", "E07", "سلفة", 7000, "فرع الشمال", "سلفة كبيرة — مثال تنبيه SAMPLE"),
    ("2026-12-12", "E07", "خصم", 300, "فرع الشمال", "خصم SAMPLE"),
    ("2026-12-01", "E08", "سلفة مرحلة", 900, "فرع الشمال", "سلفة مرحلة SAMPLE"),
    ("2026-12-09", "E09", "سلفة", 5000, "فرع الجنوب", "سلفة SAMPLE"),
    ("2026-12-11", "E10", "سلفة", 2500, "الفرع الرئيسي", "سلفة من فرع آخر SAMPLE"),
    ("2026-12-13", "E11", "خصم", 150, "فرع الجنوب", "خصم SAMPLE"),
    ("2026-12-03", "E12", "سلفة", 7000, "فرع الجنوب", "سلفة فوق حد التحذير SAMPLE"),
    ("2026-12-14", "E04", "سلفة", 5000, "الفرع الرئيسي", "سلفة SAMPLE"),
]
BRANCHES = ["الفرع الرئيسي", "فرع الشمال", "فرع الجنوب"]
DEPARTMENTS = ["التشغيل", "المبيعات", "الإدارة", "الخدمات المساندة"]
STANDARD_DAYS = 30
ADVANCE_WARN_PCT = 50

EMP_ROWS = 20      # capacity rows in موظفون / كشف مرتبات (12 SAMPLE + spare)
LEDGER_ROWS = 30   # capacity rows in سلف وخصومات (14 SAMPLE + spare)
DISCLAIMER = ("تنبيه: عينة تعليمية SAMPLE بافتراضات قابلة للتعديل — لا تحسب ضرائب كسب العمل "
              "ولا التأمينات الاجتماعية ولا أي استقطاعات قانونية. راجع محاسب المرتبات / "
              "المستشار الضريبي قبل أي صرف فعلي.")

# ------------------------------------------------------------------- styles
PLUM = "3D1230"; BURGUNDY = "7A1F3D"; GOLD = "C9A45C"; IVORY = "FAF5EC"
YELLOW = PatternFill("solid", fgColor="FFF3B0")          # input
BLUE = PatternFill("solid", fgColor="DCEBFA")            # formula
HEADER_FILL = PatternFill("solid", fgColor=PLUM)
TITLE_FILL = PatternFill("solid", fgColor=BURGUNDY)
TOTAL_FILL = PatternFill("solid", fgColor="F3EAD9")
WHITE_BOLD = Font(name="Calibri", size=11, bold=True, color=IVORY)
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color=IVORY)
BOLD = Font(name="Calibri", size=11, bold=True, color=PLUM)
NORMAL = Font(name="Calibri", size=11, color="2B1A24")
SMALL = Font(name="Calibri", size=10, color="7A6872")
THIN = Side(style="thin", color="E3D5C3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
MONEY = '#,##0.00'
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
RIGHT = Alignment(horizontal="right", vertical="center", wrap_text=True)


def sheet(wb, title, widths, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.sheet_view.rightToLeft = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    ws.oddHeader.center.text = "PayrollDesk — SAMPLE"
    ws.oddFooter.center.text = "SAMPLE — بيانات خيالية &P / &N"
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return ws


def title_row(ws, row, ncols, text):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT; c.fill = TITLE_FILL; c.alignment = RIGHT
    ws.row_dimensions[row].height = 30


def header_row(ws, row, headers):
    for i, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = WHITE_BOLD; c.fill = HEADER_FILL; c.alignment = CENTER; c.border = BORDER
    ws.row_dimensions[row].height = 34


def put(ws, row, col, value, fill=None, fmt=None, font=NORMAL, align=RIGHT):
    c = ws.cell(row=row, column=col, value=value)
    c.font = font; c.alignment = align; c.border = BORDER
    if fill is not None:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    return c


def note_row(ws, row, ncols, text, font=SMALL):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = font; c.alignment = Alignment(horizontal="right", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 30



# التواريخ: خلايا تاريخ حقيقية بتنسيق يوم/شهر/سنة في كل الشيتات
DATE_FMT = "dd/mm/yyyy"
def fix_date_cells(wb):
    import re as _re
    from datetime import date as _date
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and _re.fullmatch(r"\d{4}-\d{2}-\d{2}", v.strip()):
                    y, m, d = map(int, v.strip().split("-"))
                    try:
                        c.value = _date(y, m, d)
                    except ValueError:
                        continue
                    c.number_format = DATE_FMT
                elif c.number_format == "dd/mm/yyyy":
                    c.number_format = DATE_FMT
    return wb

wb = Workbook()

# --------------------------------------------------------------------- شرح
ws = sheet(wb, "شرح", [26, 95], first=True)
title_row(ws, 1, 2, "PayrollDesk v6 — التحكم في المرتبات والسلف والخصومات | SAMPLE")
rows = [
    ("إيه ده؟", "نظام Excel تجريبي لإدارة كشف مرتبات شهري: أساسي متناسب مع أيام العمل، مكافآت وأوفرتايم، "
                "وسجل سلف وخصومات وسلف مرحلة — بما فيها السلفة اللي اتاخدت من فرع غير فرع الموظف (عابرة للفروع)."),
    ("البيانات", "كل الأسماء والمرتبات والسلف خيالية SAMPLE للعرض والتعلم فقط — ليست بيانات شركة حقيقية."),
    ("الألوان", "أصفر = خانة إدخال تعدلها إنت. أزرق = معادلة محسوبة، ما تكتبش فوقها."),
    ("طريقة الحساب", "المرتب عن أيام العمل = الأساسي × أيام العمل ÷ الأيام القياسية | الإجمالي = المرتب عن أيام العمل + مكافأة + أوفرتايم | "
                      "الاستقطاعات = سلف + خصومات + سلف مرحلة | الصافي = الإجمالي − الاستقطاعات."),
    ("تبدأ منين؟", "1) راجع الافتراضات في شيت «إعدادات». 2) عدل الموظفين في «موظفون». "
                   "3) سجل كل سلفة/خصم بسطر في «سلف وخصومات». 4) راجع «كشف مرتبات» و«ملخص فروع». "
                   "5) اتأكد إن كل فحوصات الفروق «فحص الفروق» بصفر قبل اعتماد الكشف."),
    ("السلفة العابرة للفروع", "لو فرع الصرف مختلف عن فرع الموظف، القيد بيتعلم تلقائيا «عابرة للفروع» "
                              "عشان التسوية بين الفروع تبقى واضحة."),
    ("السلفة المرحلة", "سلفة من شهر سابق لسه ما اتخصمتش: سجلها بنوع «سلفة مرحلة» وهتتخصم من صافي الشهر الحالي."),
    ("تنبيهات", "صافي سالب، أو سلف عدت نسبة التحذير من الأساسي (قابلة للتعديل في الإعدادات) — بتظهر في عمود التنبيه."),
    ("شهر جديد", "غير «فترة المرتبات» في شيت «إعدادات» لشهر جديد (YYYY-MM)، عدل أيام العمل/المكافآت/الأوفرتايم، "
                 "وسجل قيود الشهر بتاريخها — الكشف يحسب قيود الفترة المختارة فقط."),
    ("v6 رقابة قبل الصرف (2027-01-02)", "شيت رقابة قبل الصرف: تفاصيل كل موظف بمعادلات حية من الموظفين وكشف المرتبات ومقارنة الفترات — بدون حساب، صافي صفر أو سالب، حساب بنكي مكرر بعد تطبيع الحساب بحذف المسافات والشرطات وتكبير الحروف (والحساب الفارغ لا يعد مكررا)، تغير صافي معلم بدون سبب، واستقطاعات اكبر من الاجمالي. تحت التفاصيل ملخص بعدد بنود كل نوع واعمدة قبول موثق صفراء (عدد مقبول واسم المسؤول وسبب القبول) وعدد مفتوح وجاهزية الاعتماد وفحص tie-out صفر. الحساب المكرر خارج قيمة التحويل في شيت تحويل بنكي ويظهر في الاستثناءات. القبول لا يغير ارقام المرتب ولا حساب لضرائب أو تأمينات اجتماعية هنا."),
    ("v5 مركز متابعة السلف (2026-12-29)", "شيت مركز متابعة السلف: أعمار الأقساط المتبقية مقارنة بفترة الإعدادات (غير مستحق بعد، مستحق هذه الفترة، متأخر فترة، متأخر فترتين أو أكثر، موقوف منفصل)، توقع استرداد ست فترات تبدأ بالفترة الحالية والمتأخر مرحل في أول فترة، ومتبقي كل موظف مقابل اساسيه مع تنبيهات التجاوز والتاخر والإيقاف. جدول الأقساط اسفل الشيت اصفر للادخال والباقي معادلات حية. حد التنبيه سياسة داخلية وليس حسابا قانونيا."),
    ("v4 اعتماد فترة ومقارنة وتحويل بنكي (2026-12-28)", "في تطبيق الويب: تجهيز ثم مراجعة ثم اعتماد باسم مختلف عن المعد ثم قفل يمنع التعديل، وفتح القفل بسبب في سجل تدقيق. شيت مقارنة الفترات يقارن الحالي بالسابق ويعلم التغير فوق الحد مع سبب، وشيت تحويل بنكي يبين الجاهز والاستثناءات وفحص الإجمالي. ملف Excel لا يفرض القفل بنفسه، القفل الفعلي في تطبيق الويب."),
    ("v3 طلبات سلف واسترداد (2026-12-27)", "طلب باعتماد مدير ثم مالية باسمين مختلفين وصرف منفصل وجدول أقساط وحارس صافي بسياسة داخلية قابلة للتعديل. النسب ليست حكما قانونيا."),
    ("v2 للاستخدام الفعلي (2026-12-27)", "حالة اعتماد لكل قيد (معتمدة/بانتظار الاعتماد/مرفوضة — المعتمدة فقط تخصم)، "
                 "نوع فرعي (غياب/تأخير/جزاء/سلفة طارئة)، وفترة مرتبات. في تطبيق الويب: بداية فارغة أو SAMPLE اختياري، "
                 "استيراد Excel/CSV بمعاينة وأخطاء مرقمة، نسخة JSON احتياطية، دليل استخدام، قسائم جماعية وكشف موظف."),
    ("بياناتك الفعلية", "امسح صفوف SAMPLE الصفرا وابدأ ببياناتك، أو استخدم تطبيق الويب من الرابط الحي. "
                 "البيانات المحلية في المتصفح غير مضمونة الحفظ — نزل نسخة JSON بانتظام."),
    ("المصمم", "أحمد عزت أحمد — محاسب (تقارير مالية وتسوية إيرادات وأنظمة Excel) — Cairo & Remote."),
]
r = 3
for k, v in rows:
    put(ws, r, 1, k, fill=TOTAL_FILL, font=BOLD)
    put(ws, r, 2, v)
    ws.row_dimensions[r].height = 42
    r += 1
note_row(ws, r + 1, 2, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.sheet_properties.tabColor = BURGUNDY

# ------------------------------------------------------------------ إعدادات
ws = sheet(wb, "إعدادات", [44, 20, 70])
title_row(ws, 1, 3, "الإعدادات والافتراضات القابلة للتعديل — SAMPLE")
header_row(ws, 2, ["الافتراض", "القيمة (أصفر = إدخال)", "شرح"])
put(ws, 3, 1, "الأيام القياسية في الشهر", font=BOLD)
put(ws, 3, 2, STANDARD_DAYS, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 3, 3, "الأساسي المرتب عن أيام العمل = الأساسي × أيام العمل ÷ هذا الرقم.")
put(ws, 4, 1, "نسبة تحذير السلف من المرتب الأساسي (%)", font=BOLD)
put(ws, 4, 2, ADVANCE_WARN_PCT, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 4, 3, "لو سلف الموظف عدت النسبة دي من أساسيه بيظهر تنبيه في كشف المرتبات.")
put(ws, 5, 1, "فترة المرتبات (YYYY-MM)", font=BOLD)
put(ws, 5, 2, "2026-12", fill=YELLOW, align=CENTER)
put(ws, 5, 3, "الكشف يحسب القيود المعتمدة في هذه الفترة فقط (الفترة تشتق من تاريخ القيد).")
put(ws, 6, 1, "سقف استرداد السلفة من الأساسي شهريا (%) سياسة داخلية", font=BOLD)
put(ws, 6, 2, 50, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 6, 3, "حماية الحد الأدنى للصافي لا تسمح باسترداد شهري فوق النسبة دي من الأساسي.")
put(ws, 7, 1, "الحد الأدنى للصافي من الإجمالي (%) سياسة داخلية", font=BOLD)
put(ws, 7, 2, 20, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 7, 3, "الاسترداد المسموح لا ينزل بالصافي تحت النسبة دي من الإجمالي، والباقي مرحل.")
put(ws, 8, 1, "حد طلب السلفة من الأساسي (%) سياسة داخلية", font=BOLD)
put(ws, 8, 2, 100, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 8, 3, "تنبيه عند تجاوز الطلب مع السلف المفتوحة للحد ده. ليست نسبا قانونية.")
put(ws, 9, 1, "حد تمييز تغير الصافي عن الفترة السابقة (%)", font=BOLD)
put(ws, 9, 2, 10, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 9, 3, "شيت مقارنة الفترات يعلم اي موظف أو فرع تغير صافيه فوق النسبة دي ويحتاج سبب مكتوب.")
put(ws, 10, 1, "حالة اعتماد الفترة (مسودة/تجهيز/مراجعة/معتمدة/مقفلة)", font=BOLD)
put(ws, 10, 2, "مسودة", fill=YELLOW, align=CENTER)
put(ws, 10, 3, "تسجيل يدوي في Excel. القفل الفعلي ومنع التعديل وسجل التدقيق في تطبيق الويب.")
put(ws, 11, 1, "المعد", font=BOLD)
put(ws, 11, 2, None, fill=YELLOW, align=CENTER)
put(ws, 11, 3, "اسم من جهز كشف الفترة.")
put(ws, 12, 1, "المعتمد (مختلف عن المعد)", font=BOLD)
put(ws, 12, 2, None, fill=YELLOW, align=CENTER)
put(ws, 12, 3, "اسم من اعتمد الفترة، ولازم يختلف عن المعد.")
put(ws, 13, 1, "سبب فتح القفل أن وجد", font=BOLD)
put(ws, 13, 2, None, fill=YELLOW, align=CENTER)
put(ws, 13, 3, "اكتب سبب فتح القفل هنا للتوثيق، والسجل الكامل في تطبيق الويب.")
put(ws, 14, 1, "حد تنبيه متبقي السلف من الأساسي (%) سياسة داخلية", font=BOLD)
put(ws, 14, 2, 100, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 14, 3, "مركز متابعة السلف ينبه لو إجمالي متبقي الموظف عدى النسبة دي من اساسيه. تنبيه داخلي فقط.")
note_row(ws, 15, 3, "دي افتراضات تشغيلية بتاعتك — غيرها وهتتطبق على كل المعادلات فورا.")
note_row(ws, 16, 3, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = GOLD
STD = "إعدادات!$B$3"      # standard days
WARN = "إعدادات!$B$4"     # advance warning %
PERIOD = "إعدادات!$B$5"   # payroll period YYYY-MM
CAP = "إعدادات!$B$6"
FLOOR = "إعدادات!$B$7"
VARTH = "إعدادات!$B$9"
BALALERT = "إعدادات!$B$14"

# ------------------------------------------------------------------ موظفون
ws = sheet(wb, "موظفون", [10, 22, 18, 18, 26, 16, 13, 14, 14, 18, 24])
title_row(ws, 1, 11, "سجل الموظفين — أسماء ومرتبات خيالية SAMPLE (الأصفر إدخال)")
header_row(ws, 2, ["الكود", "الاسم (SAMPLE)", "الفرع", "القسم", "الوظيفة",
                   "الأساسي الشهري", "أيام العمل", "مكافأة", "إضافي",
                   "اسم البنك (اختياري)", "رقم الحساب أو IBAN (اختياري)"])
for i in range(EMP_ROWS):
    r = 3 + i
    vals = EMPLOYEES[i] if i < len(EMPLOYEES) else ("",) * 11
    for c, v in enumerate(vals, 1):
        fmt = MONEY if c in (6, 8, 9) else ('0.00' if c == 7 else None)
        put(ws, r, c, v if v != "" else None, fill=YELLOW, fmt=fmt,
            align=CENTER if c in (1, 7) else RIGHT)
ws.auto_filter.ref = f"A2:K{2 + EMP_ROWS}"
ws.freeze_panes = "A3"
ws.print_title_rows = "1:2"
note_row(ws, 3 + EMP_ROWS + 1, 11, "صفوف صفرا فاضية جاهزة لموظفين إضافيين — املأ الكود والبيانات وهتظهر في كشف المرتبات تلقائيا.")
ws.sheet_properties.tabColor = PLUM

# ------------------------------------------------------------- سلف وخصومات
ws = sheet(wb, "سلف وخصومات", [13, 11, 22, 15, 18, 16, 15, 18, 18, 20, 12, 30])
title_row(ws, 1, 12, "سجل السلف والخصومات والسلف المرحلة — SAMPLE (الأصفر إدخال، الأزرق معادلة)")
header_row(ws, 2, ["التاريخ", "كود الموظف", "اسم الموظف", "النوع", "النوع الفرعي",
                   "حالة الاعتماد", "القيمة", "فرع الصرف", "فرع الموظف", "علامة",
                   "الفترة", "ملاحظة"])
EMP_LAST = 2 + EMP_ROWS
for i in range(LEDGER_ROWS):
    r = 3 + i
    date, code, typ, amount, taken, note = (
        ENTRIES[i] if i < len(ENTRIES) else ("", "", "", "", "", ""))
    put(ws, r, 1, date or None, fill=YELLOW, align=CENTER)
    put(ws, r, 2, code or None, fill=YELLOW, align=CENTER)
    put(ws, r, 3, f'=IF($B{r}="","",IFERROR(INDEX(موظفون!$B$3:$B${EMP_LAST},'
                   f'MATCH($B{r},موظفون!$A$3:$A${EMP_LAST},0)),"كود غير موجود"))', fill=BLUE)
    put(ws, r, 4, typ or None, fill=YELLOW, align=CENTER)
    put(ws, r, 5, None, fill=YELLOW, align=CENTER)          # subtype
    put(ws, r, 6, "معتمدة" if code else None, fill=YELLOW, align=CENTER)  # status
    put(ws, r, 7, amount if amount != "" else None, fill=YELLOW, fmt=MONEY)
    put(ws, r, 8, taken or None, fill=YELLOW)
    put(ws, r, 9, f'=IF($B{r}="","",IFERROR(INDEX(موظفون!$C$3:$C${EMP_LAST},'
                   f'MATCH($B{r},موظفون!$A$3:$A${EMP_LAST},0)),""))', fill=BLUE)
    put(ws, r, 10, f'=IF($B{r}="","",IF($H{r}<>$I{r},"⚠ عابرة للفروع",'
                   f'IF($D{r}="سلفة مرحلة","سلفة مرحلة","—")))', fill=BLUE, align=CENTER)
    put(ws, r, 11, f'=IF($A{r}="","",TEXT($A{r},"yyyy-mm"))', fill=BLUE, align=CENTER)
    put(ws, r, 12, note or None, fill=YELLOW)
LED_LAST = 2 + LEDGER_ROWS
tr = LED_LAST + 1
put(ws, tr, 4, "إجمالي المعتمد في الفترة", fill=TOTAL_FILL, font=BOLD, align=CENTER)
put(ws, tr, 7, f'=SUMIFS(G3:G{LED_LAST},F3:F{LED_LAST},"معتمدة",K3:K{LED_LAST},{PERIOD})',
    fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, tr, 10, f'=COUNTIFS(J3:J{LED_LAST},"⚠ عابرة للفروع",F3:F{LED_LAST},"معتمدة",'
                f'K3:K{LED_LAST},{PERIOD})&" قيد عابر للفروع"',
    fill=BLUE, font=BOLD, align=CENTER)
ws.auto_filter.ref = f"A2:L{LED_LAST}"
ws.freeze_panes = "A3"
ws.print_title_rows = "1:2"
note_row(ws, tr + 2, 12, "النوع: سلفة / خصم / سلفة مرحلة. الحالة: معتمدة تخصم، بانتظار الاعتماد/مرفوضة لا تخصم. لو فرع الصرف غير فرع الموظف "
                        "القيد بيتعلم «عابرة للفروع» للتسوية بين الفروع.")
ws.sheet_properties.tabColor = BURGUNDY

# --------------------------------------------------------------- كشف مرتبات
ws = sheet(wb, "كشف مرتبات", [10, 20, 16, 16, 13, 10, 14, 11, 11, 14, 12, 11, 11, 15, 14, 30])
title_row(ws, 1, 16, "كشف مرتبات الشهر — SAMPLE (كل القيم بالجنيه، الأزرق معادلات حية)")
header_row(ws, 2, ["الكود", "الاسم", "الفرع", "القسم", "الأساسي", "أيام العمل",
                   "المرتب عن أيام العمل", "مكافأة", "إضافي", "الإجمالي",
                   "سلف", "خصومات", "سلف مرحلة", "إجمالي الاستقطاعات", "الصافي", "تنبيه"])
LED = "'سلف وخصومات'"
for i in range(EMP_ROWS):
    r = 3 + i
    guard = f'IF(موظفون!$A{r}="","",'
    put(ws, r, 1, f'={guard}موظفون!$A{r})', fill=BLUE, align=CENTER)
    put(ws, r, 2, f'={guard}موظفون!$B{r})', fill=BLUE)
    put(ws, r, 3, f'={guard}موظفون!$C{r})', fill=BLUE)
    put(ws, r, 4, f'={guard}موظفون!$D{r})', fill=BLUE)
    put(ws, r, 5, f'={guard}موظفون!$F{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'={guard}موظفون!$G{r})', fill=BLUE, fmt='0.00', align=CENTER)
    put(ws, r, 7, f'={guard}ROUND($E{r}*$F{r}/{STD},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 8, f'={guard}موظفون!$H{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 9, f'={guard}موظفون!$I{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 10, f'={guard}ROUND($G{r}+$H{r}+$I{r},2))', fill=BLUE, fmt=MONEY)
    for col, typ in ((11, "سلفة"), (12, "خصم"), (13, "سلفة مرحلة")):
        put(ws, r, col,
            f'={guard}SUMIFS({LED}!$G$3:$G${LED_LAST},{LED}!$B$3:$B${LED_LAST},$A{r},'
            f'{LED}!$D$3:$D${LED_LAST},"{typ}",{LED}!$F$3:$F${LED_LAST},"معتمدة",'
            f'{LED}!$K$3:$K${LED_LAST},{PERIOD}))', fill=BLUE, fmt=MONEY)
    put(ws, r, 14, f'={guard}ROUND($K{r}+$L{r}+$M{r},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 15, f'={guard}ROUND($J{r}-$N{r},2))', fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 16,
        f'={guard}IF($O{r}<0,"⛔ صافي سالب — راجع السلف قبل الصرف",'
        f'IF($K{r}>$E{r}*{WARN}/100,"⚠ السلف عدت حد التحذير","✓ سليم")))',
        fill=BLUE)
PAY_LAST = 2 + EMP_ROWS
tr = PAY_LAST + 1
put(ws, tr, 2, "الإجمالي العام", fill=TOTAL_FILL, font=BOLD)
for col in (5, 7, 8, 9, 10, 11, 12, 13, 14, 15):
    L = get_column_letter(col)
    put(ws, tr, col, f"=SUM({L}3:{L}{PAY_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
ws.auto_filter.ref = f"A2:P{PAY_LAST}"
ws.freeze_panes = "C3"
ws.print_title_rows = "1:2"
note_row(ws, tr + 2, 16, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.sheet_properties.tabColor = GOLD
PAY_TOTAL_ROW = tr

# --------------------------------------------------------------- ملخص فروع
ws = sheet(wb, "ملخص فروع", [22, 14, 16, 14, 14, 14, 18, 16])
title_row(ws, 1, 8, "ملخص المرتبات حسب الفرع والقسم — SAMPLE")
header_row(ws, 2, ["الفرع", "عدد الموظفين", "الإجمالي", "سلف", "خصومات",
                   "سلف مرحلة", "إجمالي الاستقطاعات", "الصافي"])
PAY = "'كشف مرتبات'"
r = 3
branch_first = r
for b in BRANCHES:
    put(ws, r, 1, b, font=BOLD)
    put(ws, r, 2, f'=COUNTIF({PAY}!$C$3:$C${PAY_LAST},$A{r})', fill=BLUE, align=CENTER)
    for col, src in ((3, "J"), (4, "K"), (5, "L"), (6, "M"), (7, "N"), (8, "O")):
        put(ws, r, col,
            f'=SUMIFS({PAY}!${src}$3:${src}${PAY_LAST},{PAY}!$C$3:$C${PAY_LAST},$A{r})',
            fill=BLUE, fmt=MONEY)
    r += 1
branch_last = r - 1
put(ws, r, 1, "الإجمالي العام", fill=TOTAL_FILL, font=BOLD)
for col in range(2, 9):
    L = get_column_letter(col)
    put(ws, r, col, f"=SUM({L}{branch_first}:{L}{branch_last})", fill=BLUE,
        fmt=MONEY if col > 2 else '0', font=BOLD,
        align=CENTER if col == 2 else RIGHT)
branch_total_row = r
r += 2
header_row(ws, r, ["القسم", "عدد الموظفين", "الإجمالي", "سلف", "خصومات",
                   "سلف مرحلة", "إجمالي الاستقطاعات", "الصافي"])
r += 1
dept_first = r
for dpt in DEPARTMENTS:
    put(ws, r, 1, dpt, font=BOLD)
    put(ws, r, 2, f'=COUNTIF({PAY}!$D$3:$D${PAY_LAST},$A{r})', fill=BLUE, align=CENTER)
    for col, src in ((3, "J"), (4, "K"), (5, "L"), (6, "M"), (7, "N"), (8, "O")):
        put(ws, r, col,
            f'=SUMIFS({PAY}!${src}$3:${src}${PAY_LAST},{PAY}!$D$3:$D${PAY_LAST},$A{r})',
            fill=BLUE, fmt=MONEY)
    r += 1
dept_last = r - 1
put(ws, r, 1, "الإجمالي العام", fill=TOTAL_FILL, font=BOLD)
for col in range(2, 9):
    L = get_column_letter(col)
    put(ws, r, col, f"=SUM({L}{dept_first}:{L}{dept_last})", fill=BLUE,
        fmt=MONEY if col > 2 else '0', font=BOLD,
        align=CENTER if col == 2 else RIGHT)
dept_total_row = r
ws.freeze_panes = "A3"
ws.print_title_rows = "1:2"
note_row(ws, r + 2, 8, "مجموع الفروع ومجموع الأقسام لازم يساووا إجمالي كشف المرتبات — الفروق في شيت «فحص الفروق».")
ws.sheet_properties.tabColor = PLUM


# ------------------------------------------------------- طلبات سلف واسترداد v3
ws = sheet(wb, "طلبات سلف واسترداد", [11,20,14,20,16,16,16,14,14,14,14,14,14,14,14])
title_row(ws, 1, 15, "طلبات السلف وجدول الاسترداد وحماية الحد الأدنى للصافي v3 — SAMPLE وسياسة داخلية قابلة للتعديل")
header_row(ws, 2, ["كود الموظف","الاسم","مبلغ السلفة","الحالة","مقدم الطلب","اعتماد المدير",
                   "اعتماد المالية","بداية الاسترداد","عدد الأقساط","القسط الشهري","المسدد",
                   "المتبقي","مستحق الفترة","المسموح بخصمه","مرحل"])
ADV_ROWS=[("E01","كريم سامي",6000,"مصروفة","كريم سامي","مدير SAMPLE","مالية SAMPLE","2027-01",3,2000,0),
          ("E07","طارق حسن",9000,"بانتظار المدير","طارق حسن","","","2027-01",6,1500,0)]
for i in range(20):
    r=3+i; vals=ADV_ROWS[i] if i<len(ADV_ROWS) else ("",)*11
    for c,v in enumerate(vals,1):
        put(ws,r,c,v if v!="" else None,fill=YELLOW,fmt=MONEY if c in (3,10,11) else None,align=CENTER if c in (1,8,9) else RIGHT)
    put(ws,r,12,f'=IF($A{r}="","",ROUND($C{r}-$K{r},2))',fill=BLUE,fmt=MONEY)
    put(ws,r,13,f'=IF($A{r}="","",IF(AND($D{r}="مصروفة",$H{r}<={PERIOD}),MIN($L{r},$J{r}),0))',fill=BLUE,fmt=MONEY)
    put(ws,r,14,f'=IF($A{r}="","",ROUND(MAX(0,MIN($M{r},INDEX(موظفون!$F$3:$F${EMP_LAST},MATCH($A{r},موظفون!$A$3:$A${EMP_LAST},0))*{CAP}/100,INDEX({PAY}!$J$3:$J${PAY_LAST},MATCH($A{r},{PAY}!$A$3:$A${PAY_LAST},0))-INDEX({PAY}!$N$3:$N${PAY_LAST},MATCH($A{r},{PAY}!$A$3:$A${PAY_LAST},0))-INDEX({PAY}!$J$3:$J${PAY_LAST},MATCH($A{r},{PAY}!$A$3:$A${PAY_LAST},0))*{FLOOR}/100)),2))',fill=BLUE,fmt=MONEY)
    put(ws,r,15,f'=IF($A{r}="","",ROUND($M{r}-$N{r},2))',fill=BLUE,fmt=MONEY)
ws.auto_filter.ref="A2:O22"; ws.freeze_panes="A3"; ws.print_title_rows="1:2"
note_row(ws,24,15,"حماية الحد الأدنى للصافي سياسة داخلية قابلة للتعديل من الإعدادات وليس حسابا قانونيا. المسموح يطبق كقيد سلفة معتمد في تطبيق الويب والمرحل يبقى في الجدول.")
ws.sheet_properties.tabColor=BURGUNDY


# ------------------------------------------------- مقارنة الفترات v4
# Previous-period SAMPLE inputs derived from current SAMPLE with small shifts;
# yellow = previous inputs the user overwrites, blue = live current/change.
_prev = {}
for _e in EMPLOYEES:
    _gross = round(_e[5] * _e[6] / STANDARD_DAYS, 2) + _e[7] + _e[8]
    _adv = sum(x[3] for x in ENTRIES if x[1] == _e[0] and x[2] == "سلفة")
    _ded = sum(x[3] for x in ENTRIES if x[1] == _e[0] and x[2] != "سلفة")
    _pg, _pa, _pd = round(_gross * 0.96, 2), round(_adv * 0.8, 2), round(_ded * 0.9, 2)
    _prev[_e[0]] = (_pg, _pa, _pd, round(_pg - _pa - _pd, 2))
ws = sheet(wb, "مقارنة الفترات",
           [10, 20, 16, 14, 12, 16, 14, 14, 12, 16, 14, 13, 13, 13, 13, 13, 22, 30])
title_row(ws, 1, 18, "مقارنة الفترة الحالية بالسابقة v4 — SAMPLE (اصفر = سابق يدخل يدويا، ازرق = معادلة)")
header_row(ws, 2, ["الكود", "الاسم", "الفرع", "إجمالي حالي", "سلف حالية",
                   "خصومات ومرحلة حالية", "صافي حالي", "إجمالي سابق", "سلف سابقة",
                   "خصومات ومرحلة سابقة", "صافي سابق", "تغير الإجمالي", "تغير السلف",
                   "تغير الخصومات", "تغير الصافي", "تغير الصافي %", "تعليم", "سبب التغير"])
for i in range(EMP_ROWS):
    r = 3 + i
    guard = f'IF({PAY}!$A{r}="","",'
    put(ws, r, 1, f'={guard}{PAY}!$A{r})', fill=BLUE, align=CENTER)
    put(ws, r, 2, f'={guard}{PAY}!$B{r})', fill=BLUE)
    put(ws, r, 3, f'={guard}{PAY}!$C{r})', fill=BLUE)
    put(ws, r, 4, f'={guard}{PAY}!$J{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'={guard}{PAY}!$K{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 6, f'={guard}ROUND({PAY}!$L{r}+{PAY}!$M{r},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 7, f'={guard}{PAY}!$O{r})', fill=BLUE, fmt=MONEY, font=BOLD)
    pv = _prev[EMPLOYEES[i][0]] if i < len(EMPLOYEES) else ("", "", "", "")
    for c, v in enumerate(pv, 8):
        put(ws, r, c, v if v != "" else None, fill=YELLOW, fmt=MONEY)
    put(ws, r, 12, f'={guard}ROUND($D{r}-$H{r},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 13, f'={guard}ROUND($E{r}-$I{r},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 14, f'={guard}ROUND($F{r}-$J{r},2))', fill=BLUE, fmt=MONEY)
    put(ws, r, 15, f'={guard}ROUND($G{r}-$K{r},2))', fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 16, f'={guard}IF($K{r}=0,"",$O{r}/ABS($K{r})))', fill=BLUE, fmt='0.00%', align=CENTER)
    put(ws, r, 17, f'={guard}IF(OR(AND($K{r}=0,$G{r}<>0),'
                   f'AND($K{r}<>0,ABS($O{r}/ABS($K{r}))>{VARTH}/100)),'
                   f'"⚠ فوق الحد — اكتب السبب","✓ ضمن الحد"))', fill=BLUE, align=CENTER)
    put(ws, r, 18, None, fill=YELLOW)
VAR_LAST = 2 + EMP_ROWS
tr = VAR_LAST + 1
put(ws, tr, 2, "الإجمالي", fill=TOTAL_FILL, font=BOLD)
for col in (4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15):
    L = get_column_letter(col)
    put(ws, tr, col, f"=SUM({L}3:{L}{VAR_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
VAR_TOTAL_ROW = tr
r = tr + 2
header_row(ws, r, ["الفرع", "", "", "إجمالي حالي", "سلف حالية", "خصومات ومرحلة حالية",
                   "صافي حالي", "", "", "", "صافي سابق", "", "", "", "تغير الصافي",
                   "تغير الصافي %", "تعليم", "سبب التغير"])
r += 1
VAR = "'مقارنة الفترات'"
for b in BRANCHES:
    put(ws, r, 1, b, font=BOLD)
    for col, src in ((4, "D"), (5, "E"), (6, "F"), (7, "G"), (11, "K")):
        put(ws, r, col, f'=SUMIFS({VAR}!${src}$3:${src}${VAR_LAST},'
                        f'{VAR}!$C$3:$C${VAR_LAST},$A{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 15, f"=ROUND($G{r}-$K{r},2)", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 16, f'=IF($K{r}=0,"",$O{r}/ABS($K{r}))', fill=BLUE, fmt='0.00%', align=CENTER)
    put(ws, r, 17, f'=IF(OR(AND($K{r}=0,$G{r}<>0),'
                   f'AND($K{r}<>0,ABS($O{r}/ABS($K{r}))>{VARTH}/100)),'
                   f'"⚠ فوق الحد — اكتب السبب","✓ ضمن الحد")', fill=BLUE, align=CENTER)
    put(ws, r, 18, None, fill=YELLOW)
    r += 1
ws.auto_filter.ref = f"A2:R{VAR_LAST}"
ws.freeze_panes = "D3"
ws.print_title_rows = "1:2"
note_row(ws, r + 1, 18, "الخصومات تشمل الخصومات والسلف المرحلة. حد التعليم من شيت الإعدادات. "
                        "اكتب سبب كل تغير عليه تنبيه قبل اعتماد الفترة. أرقام الفترة السابقة SAMPLE وتستبدل ببياناتك.")
ws.sheet_properties.tabColor = BURGUNDY

# ------------------------------------------------------ تحويل بنكي v4
ws = sheet(wb, "تحويل بنكي", [10, 20, 18, 26, 14, 16, 38, 12, 26, 26, 16])
title_row(ws, 1, 11, "ملف التحويل البنكي v4 + حساب مكرر v6 — SAMPLE (يصدر من التطبيق لفترة معتمدة أو مقفلة فقط)")
header_row(ws, 2, ["الكود", "الاسم", "اسم البنك", "رقم الحساب أو IBAN", "الصافي",
                   "قيمة التحويل", "استثناء", "الفترة", "المرجع",
                   "الحساب المطبع", "حساب مكرر؟"])
for i in range(EMP_ROWS):
    r = 3 + i
    guard = f'IF(موظفون!$A{r}="","",'
    put(ws, r, 1, f'={guard}موظفون!$A{r})', fill=BLUE, align=CENTER)
    put(ws, r, 2, f'={guard}موظفون!$B{r})', fill=BLUE)
    put(ws, r, 3, f'={guard}موظفون!$J{r})', fill=BLUE)
    put(ws, r, 4, f'={guard}موظفون!$K{r})', fill=BLUE)
    put(ws, r, 5, f'={guard}{PAY}!$O{r})', fill=BLUE, fmt=MONEY)
    # Normalized account: remove spaces and hyphens, uppercase. Empty stays
    # empty and is never counted as a duplicate (COUNTIF guard below).
    put(ws, r, 10, f'={guard}IF($D{r}="","",UPPER(SUBSTITUTE(SUBSTITUTE($D{r}," ",""),"-",""))))',
        fill=BLUE)
    put(ws, r, 11, f'={guard}IF(AND($J{r}<>"",COUNTIF($J$3:$J${2 + EMP_ROWS},$J{r})>1),"نعم","لا"))',
        fill=BLUE, align=CENTER)
    put(ws, r, 6, f'={guard}IF(OR($D{r}="",$K{r}="نعم",$E{r}<=0),0,$E{r}))',
        fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 7, f'={guard}IF($D{r}="","بيانات بنكية ناقصة: رقم الحساب أو IBAN غير مسجل",'
                   f'IF($K{r}="نعم","حساب بنكي مكرر: الحساب مستخدم لاكتر من موظف — راجع قبل التحويل",'
                   f'IF($E{r}<=0,"الصافي صفر أو سالب ولا يصلح للتحويل",""))))', fill=BLUE)
    put(ws, r, 8, f'={guard}{PERIOD})', fill=BLUE, align=CENTER)
    put(ws, r, 9, f'={guard}"PAYROLL-"&{PERIOD}&"-"&$A{r})', fill=BLUE)
BANK_LAST = 2 + EMP_ROWS
tr = BANK_LAST + 1
put(ws, tr, 2, "إجمالي التحويل", fill=TOTAL_FILL, font=BOLD)
put(ws, tr, 5, f"=SUM(E3:E{BANK_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, tr, 6, f"=SUM(F3:F{BANK_LAST})", fill=BLUE, fmt=MONEY, font=BOLD)
BANK_TOTAL_ROW = tr
put(ws, tr + 1, 2, "إجمالي الاستثناءات", fill=TOTAL_FILL, font=BOLD)
put(ws, tr + 1, 5, f'=SUMPRODUCT(--($G$3:$G${BANK_LAST}<>""),$E$3:$E${BANK_LAST})',
    fill=BLUE, fmt=MONEY, font=BOLD)
BANK_EXC_ROW = tr + 1
put(ws, tr + 2, 2, "فرق الفحص (تحويل + استثناءات - صافي الكشف)", fill=TOTAL_FILL, font=BOLD)
put(ws, tr + 2, 5, f"=ROUND($F{BANK_TOTAL_ROW}+$E{BANK_EXC_ROW}-$E{BANK_TOTAL_ROW},2)",
    fill=BLUE, fmt=MONEY, font=BOLD)
BANK_CHECK_ROW = tr + 2
ws.auto_filter.ref = f"A2:K{BANK_LAST}"
ws.freeze_panes = "C3"
ws.print_title_rows = "1:2"
note_row(ws, tr + 4, 11, "الاستثناءات لا تحذف بصمت: من بدون حساب أو حسابه مكرر مع موظف آخر أو صافي صفر أو سالب يظهر بسبب ولا يدخل قيمة التحويل. الحساب المطبع يحذف المسافات والشرطات ويكبر الحروف قبل المقارنة، والحساب الفارغ لا يعد مكررا. "
                        "صيغة CSV في تطبيق الويب عامة، راجع متطلبات بنكك قبل الرفع. "
                        "حالة الفترة في الإعدادات تسجيل يدوي هنا والقفل الفعلي في التطبيق.")
ws.sheet_properties.tabColor = GOLD

# ------------------------------------------------- مركز متابعة السلف v5
# Installment table (yellow inputs) drives aging / forecast / balances
# with live formulas. SAMPLE rows mirror the one disbursed SAMPLE advance.
ws = sheet(wb, "مركز متابعة السلف",
           [13, 20, 16, 15, 14, 13, 13, 12, 15, 20, 14, 34, 13, 18])
title_row(ws, 1, 14, "مركز متابعة السلف v5 — أعمار ومتأخرات وتوقع استرداد ومتبقي موظف | SAMPLE")
INST_FIRST, INST_LAST = 48, 77          # 30 installment capacity rows
INST = f"$I${INST_FIRST}:$I${INST_LAST}"       # remaining
INST_CODE = f"$A${INST_FIRST}:$A${INST_LAST}"
INST_DUE = f"$D${INST_FIRST}:$D${INST_LAST}"
INST_HELD = f"$H${INST_FIRST}:$H${INST_LAST}"
INST_BUCKET = f"$J${INST_FIRST}:$J${INST_LAST}"
INST_IDX = f"$M${INST_FIRST}:$M${INST_LAST}"
# --- aging summary rows 2-9
put(ws, 2, 1, "أعمار الأقساط المتبقية مقارنة بفترة الإعدادات", fill=TOTAL_FILL, font=BOLD)
header_row(ws, 3, ["فئة العمر", "عدد الأقساط", "المبلغ المتبقي", "ملاحظة"] + [""] * 9)
AGING = [("غير مستحق بعد", "استحقاقه بعد الفترة الحالية"),
         ("مستحق هذه الفترة", "غير موقوف ويستحق في الفترة الحالية"),
         ("متأخر فترة واحدة", "غير موقوف وفاتت فترة واحدة"),
         ("متأخر فترتين أو أكثر", "غير موقوف وفاتت فترتان أو أكثر"),
         ("موقوف", "منفصل دائما عن المستحق والمتأخر والتوقع")]
for i, (label, note) in enumerate(AGING):
    r = 4 + i
    put(ws, r, 1, label, font=BOLD)
    put(ws, r, 2, f'=COUNTIFS({INST_BUCKET},$A{r},{INST},">0")', fill=BLUE, align=CENTER)
    put(ws, r, 3, f'=SUMIFS({INST},{INST_BUCKET},$A{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 4, note)
put(ws, 9, 1, "إجمالي المتبقي", fill=TOTAL_FILL, font=BOLD)
put(ws, 9, 2, "=SUM(B4:B8)", fill=BLUE, font=BOLD, align=CENTER)
put(ws, 9, 3, "=SUM(C4:C8)", fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, 9, 4, "لازم يساوي مجموع متبقي جدول الأقساط تحت وأرصدة الموظفين — الفحص في شيت فحص الفروق.")
AGING_TOTAL_ROW = 9
# --- 6-period forecast rows 11-20
put(ws, 11, 1, "توقع الاسترداد — ست فترات تبدأ بالفترة الحالية", fill=TOTAL_FILL, font=BOLD)
header_row(ws, 12, ["الفترة", "مجدول", "متأخر مرحل", "موقوف", "الإجمالي المتوقع",
                    "عدد الأقساط المجدولة"] + [""] * 7)
for i in range(6):
    r = 13 + i
    put(ws, r, 1,
        f'=TEXT(DATE(VALUE(LEFT({PERIOD},4)),VALUE(MID({PERIOD},6,2))+{i},1),"YYYY-MM")',
        fill=BLUE, align=CENTER, font=BOLD)
    put(ws, r, 2, f'=SUMIFS({INST},{INST_DUE},$A{r},{INST_HELD},"لا")', fill=BLUE, fmt=MONEY)
    put(ws, r, 3, "=ROUND($C$6+$C$7,2)" if i == 0 else 0, fill=BLUE, fmt=MONEY)
    if i == 0:
        put(ws, r, 4, f'=SUMPRODUCT(({INST_HELD}="نعم")*({INST_DUE}<>"")*'
                      f'({INST_DUE}<=$A{r}),{INST})', fill=BLUE, fmt=MONEY)
    else:
        put(ws, r, 4, f'=SUMIFS({INST},{INST_DUE},$A{r},{INST_HELD},"نعم")',
            fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f"=ROUND($B{r}+$C{r},2)", fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 6, f'=COUNTIFS({INST_DUE},$A{r},{INST_HELD},"لا",{INST},">0")',
        fill=BLUE, align=CENTER)
put(ws, 19, 1, "إجمالي ست فترات", fill=TOTAL_FILL, font=BOLD)
for col in (2, 3, 4, 5):
    L = get_column_letter(col)
    put(ws, 19, col, f"=SUM({L}13:{L}18)", fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, 20, 1, "بعد ست فترات", fill=TOTAL_FILL, font=BOLD)
put(ws, 20, 2, f'=SUMPRODUCT(({INST_HELD}="لا")*({INST_DUE}>$A$18),{INST})',
    fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, 20, 4, f'=SUMPRODUCT(({INST_HELD}="نعم")*({INST_DUE}>$A$18),{INST})',
    fill=BLUE, fmt=MONEY, font=BOLD)
put(ws, 20, 5, "الموقوف لا يدخل الإجمالي المتوقع")
FORECAST_TOTAL_ROW = 19
# --- per-employee balances rows 22-44
put(ws, 22, 1, "متبقي كل موظف وتنبيهاته — حد التنبيه من الإعدادات", fill=TOTAL_FILL, font=BOLD)
header_row(ws, 23, ["الكود", "الاسم", "الفرع", "الأساسي", "إجمالي المتبقي",
                    "نسبته من الأساسي", "متأخر", "موقوف", "المستحق التالي",
                    "مبلغ المستحق التالي", "تنبيهات", "", ""])
BAL_FIRST, BAL_LAST = 24, 23 + EMP_ROWS
for i in range(EMP_ROWS):
    r = BAL_FIRST + i
    er = 3 + i
    guard = f'IF(موظفون!$A{er}="","",'
    put(ws, r, 1, f'={guard}موظفون!$A{er})', fill=BLUE, align=CENTER)
    put(ws, r, 2, f'={guard}موظفون!$B{er})', fill=BLUE)
    put(ws, r, 3, f'={guard}موظفون!$C{er})', fill=BLUE)
    put(ws, r, 4, f'={guard}موظفون!$F{er})', fill=BLUE, fmt=MONEY)
    put(ws, r, 5, f'={guard}SUMIFS({INST},{INST_CODE},$A{r}))', fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 6, f'={guard}IF($D{r}>0,$E{r}/$D{r},""))', fill=BLUE, fmt='0.00%', align=CENTER)
    put(ws, r, 7, f'={guard}SUMIFS({INST},{INST_CODE},$A{r},{INST_BUCKET},"متأخر*"))',
        fill=BLUE, fmt=MONEY)
    put(ws, r, 8, f'={guard}SUMIFS({INST},{INST_CODE},$A{r},{INST_HELD},"نعم"))',
        fill=BLUE, fmt=MONEY)
    # Next due = first listed non-held remaining installment for the employee
    # (helper key in column N); keep each employee rows in due order.
    put(ws, r, 9,
        f'={guard}IFERROR(INDEX({INST_DUE},MATCH($A{r}&"|next",'
        f'$N${INST_FIRST}:$N${INST_LAST},0)),""))',
        fill=BLUE, align=CENTER)
    put(ws, r, 10,
        f'={guard}IF($I{r}="",0,SUMIFS({INST},{INST_CODE},$A{r},{INST_DUE},$I{r},{INST_HELD},"لا")))',
        fill=BLUE, fmt=MONEY)
    put(ws, r, 11,
        f'={guard}IF($E{r}<=0,"",IF(AND($D{r}>0,$E{r}/$D{r}*100>{BALALERT}),'
        f'"المتبقي فوق حد التنبيه ","")&IF(AND($D{r}<=0,$E{r}>0),"لا يوجد أساسي للمقارنة ","")&'
        f'IF($G{r}>0,"يوجد قسط متأخر ","")&IF($H{r}>0,"يوجد قسط موقوف","")))',
        fill=BLUE)
BAL_TOTAL_ROW = BAL_LAST + 1
put(ws, BAL_TOTAL_ROW, 2, "إجمالي أرصدة الموظفين", fill=TOTAL_FILL, font=BOLD)
for col in (5, 7, 8):
    L = get_column_letter(col)
    put(ws, BAL_TOTAL_ROW, col, f"=SUM({L}{BAL_FIRST}:{L}{BAL_LAST})",
        fill=BLUE, fmt=MONEY, font=BOLD)
# --- installment schedule input rows 46-78
put(ws, 46, 1, "جدول الأقساط — اصفر إدخال من طلبات السلف المصروفة، ازرق معادلة",
    fill=TOTAL_FILL, font=BOLD)
header_row(ws, 47, ["كود الموظف", "الاسم", "مرجع الطلب", "فترة الاستحقاق",
                    "القسط", "نقدي", "مخصوم", "موقوف؟", "المتبقي",
                    "فئة العمر", "شهور التاخر", "ملاحظة", "رقم الفترة",
                    "مفتاح المستحق التالي"])
SAMPLE_INSTALLMENTS = [("E01", "a1", "2027-01", 2000, 0, 0, "لا"),
                       ("E01", "a1", "2027-02", 2000, 0, 0, "لا"),
                       ("E01", "a1", "2027-03", 2000, 0, 0, "لا")]
for i in range(INST_LAST - INST_FIRST + 1):
    r = INST_FIRST + i
    code, ref, due, amt, cash, applied, held = (
        SAMPLE_INSTALLMENTS[i] if i < len(SAMPLE_INSTALLMENTS)
        else ("", "", "", "", "", "", "لا"))
    put(ws, r, 1, code or None, fill=YELLOW, align=CENTER)
    put(ws, r, 2, f'=IF($A{r}="","",IFERROR(INDEX(موظفون!$B$3:$B${EMP_LAST},'
                  f'MATCH($A{r},موظفون!$A$3:$A${EMP_LAST},0)),"كود غير موجود"))', fill=BLUE)
    put(ws, r, 3, ref or None, fill=YELLOW, align=CENTER)
    put(ws, r, 4, due or None, fill=YELLOW, align=CENTER)
    put(ws, r, 5, amt if amt != "" else None, fill=YELLOW, fmt=MONEY)
    put(ws, r, 6, cash if cash != "" else None, fill=YELLOW, fmt=MONEY)
    put(ws, r, 7, applied if applied != "" else None, fill=YELLOW, fmt=MONEY)
    put(ws, r, 8, held, fill=YELLOW, align=CENTER)
    put(ws, r, 9, f'=IF($A{r}="","",ROUND(MAX(0,$E{r}-$F{r}-$G{r}),2))', fill=BLUE, fmt=MONEY)
    diff = (f'((VALUE(LEFT({PERIOD},4))-VALUE(LEFT($D{r},4)))*12'
            f'+VALUE(MID({PERIOD},6,2))-VALUE(MID($D{r},6,2)))')
    put(ws, r, 10,
        f'=IF(OR($A{r}="",$I{r}="",$I{r}<=0),"",IF($H{r}="نعم","موقوف",'
        f'IF({diff}<0,"غير مستحق بعد",IF({diff}=0,"مستحق هذه الفترة",'
        f'IF({diff}=1,"متأخر فترة واحدة","متأخر فترتين أو أكثر")))))',
        fill=BLUE, align=CENTER)
    put(ws, r, 11, f'=IF(OR($A{r}="",$H{r}="نعم",$I{r}="",$I{r}<=0),0,MAX(0,{diff}))',
        fill=BLUE, align=CENTER)
    put(ws, r, 12, "قسط SAMPLE من سلفة مصروفة" if code else None, fill=YELLOW)
    put(ws, r, 13, f'=IF($D{r}="","",VALUE(LEFT($D{r},4))*12+VALUE(MID($D{r},6,2))-1)',
        fill=BLUE, align=CENTER)
    put(ws, r, 14, f'=IF(AND($A{r}<>"",$I{r}>0,$H{r}="لا"),$A{r}&"|next","")',
        fill=BLUE, align=CENTER)
INST_TOTAL_ROW = INST_LAST + 1
put(ws, INST_TOTAL_ROW, 4, "مجموع متبقي الجدول", fill=TOTAL_FILL, font=BOLD)
put(ws, INST_TOTAL_ROW, 9, f"=SUM(I{INST_FIRST}:I{INST_LAST})", fill=BLUE,
    fmt=MONEY, font=BOLD)
ws.auto_filter.ref = f"A47:N{INST_LAST}"
ws.freeze_panes = "A3"
ws.print_title_rows = "1:2"
note_row(ws, INST_TOTAL_ROW + 2, 14,
         "الموقوف منفصل دائما: لا يدخل المتأخر ولا الإجمالي المتوقع. المتأخر المرحل يظهر في أول فترة توقع فقط. "
         "رتب أقساط كل موظف بترتيب الاستحقاق لان المستحق التالي هنا أول قسط غير موقوف متبقي في الجدول. "
         "حد تنبيه المتبقي سياسة داخلية من الإعدادات وليس حسابا قانونيا، ولا حساب لضرائب أو تأمينات اجتماعية هنا.")
ws.sheet_properties.tabColor = BURGUNDY
CTRL = "'مركز متابعة السلف'"



# ------------------------------------------------- رقابة قبل الصرف v6
# Detail first (one row per employee, live formulas), then a summary by
# exception type with manual documented-clearance columns (yellow), then
# indicators and the bank-transfer tie-out. A duplicate account is counted
# once per normalized account (first occurrence column N), mirroring the app.
ws = sheet(wb, "رقابة قبل الصرف",
           [10, 20, 26, 26, 12, 14, 16, 14, 13, 15, 13, 19, 21, 17, 24])
title_row(ws, 1, 15, "رقابة قبل الصرف v6 — استثناءات وقبول موثق قبل الاعتماد | SAMPLE")
header_row(ws, 2, ["الكود", "الاسم", "رقم الحساب كما هو", "الحساب المطبع",
                   "تكرار الحساب", "الإجمالي", "إجمالي الاستقطاعات", "الصافي",
                   "بدون حساب؟", "صافي صفر أو سالب؟", "حساب مكرر؟",
                   "استقطاعات أكبر من الإجمالي؟", "تغير معلم بدون سبب؟",
                   "بند حساب مكرر (واحد لكل حساب)", "سبب التغير من المقارنة"])
PRE_FIRST, PRE_LAST = 3, 2 + EMP_ROWS
VAR = "'مقارنة الفترات'"
for i in range(EMP_ROWS):
    r = PRE_FIRST + i
    guard = f'IF(موظفون!$A{r}="","",'
    put(ws, r, 1, f'={guard}موظفون!$A{r})', fill=BLUE, align=CENTER)
    put(ws, r, 2, f'={guard}موظفون!$B{r})', fill=BLUE)
    put(ws, r, 3, f'={guard}موظفون!$K{r})', fill=BLUE)
    put(ws, r, 4, f'={guard}IF($C{r}="","",UPPER(SUBSTITUTE(SUBSTITUTE($C{r}," ",""),"-",""))))',
        fill=BLUE)
    put(ws, r, 5, f'={guard}IF($D{r}="","",COUNTIF($D${PRE_FIRST}:$D${PRE_LAST},$D{r})))',
        fill=BLUE, align=CENTER)
    put(ws, r, 6, f'={guard}{PAY}!$J{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 7, f'={guard}{PAY}!$N{r})', fill=BLUE, fmt=MONEY)
    put(ws, r, 8, f'={guard}{PAY}!$O{r})', fill=BLUE, fmt=MONEY, font=BOLD)
    put(ws, r, 9, f'={guard}IF($C{r}="","نعم","لا"))', fill=BLUE, align=CENTER)
    put(ws, r, 10, f'={guard}IF($H{r}<=0,"نعم","لا"))', fill=BLUE, align=CENTER)
    put(ws, r, 11, f'={guard}IF(AND($D{r}<>"",$E{r}>1),"نعم","لا"))',
        fill=BLUE, align=CENTER)
    put(ws, r, 12, f'={guard}IF($G{r}>$F{r},"نعم","لا"))', fill=BLUE, align=CENTER)
    put(ws, r, 13, f'={guard}IF(AND(ISNUMBER(SEARCH("فوق الحد",{VAR}!$Q{r})),'
                   f'{VAR}!$R{r}=""),"نعم","لا"))', fill=BLUE, align=CENTER)
    put(ws, r, 14, f'={guard}IF(AND($D{r}<>"",$E{r}>1,'
                   f'COUNTIF($D${PRE_FIRST}:$D{r},$D{r})=1),"نعم","لا"))',
        fill=BLUE, align=CENTER)
    put(ws, r, 15, f'={guard}{VAR}!$R{r})', fill=BLUE)
PRE_TOTAL_ROW = PRE_LAST + 1
put(ws, PRE_TOTAL_ROW, 2, "الإجمالي وعدد العلامات", fill=TOTAL_FILL, font=BOLD)
for col in (6, 7, 8):
    L = get_column_letter(col)
    put(ws, PRE_TOTAL_ROW, col, f"=SUM({L}{PRE_FIRST}:{L}{PRE_LAST})",
        fill=BLUE, fmt=MONEY, font=BOLD)
for col in (9, 10, 11, 12, 13, 14):
    L = get_column_letter(col)
    put(ws, PRE_TOTAL_ROW, col,
        f'=COUNTIF({L}{PRE_FIRST}:{L}{PRE_LAST},"نعم")',
        fill=BLUE, font=BOLD, align=CENTER)
ws.auto_filter.ref = f"A2:O{PRE_LAST}"
# --- summary by exception type + manual documented clearance (yellow)
sr = PRE_TOTAL_ROW + 2
put(ws, sr, 1, "ملخص الاستثناءات والقبول الموثق — الأصفر قبول يدوي موثق",
    fill=TOTAL_FILL, font=BOLD)
hr = sr + 1
for c1, c2, label in ((1, 2, "نوع الاستثناء"), (3, 3, "عدد البنود"),
                      (4, 4, "مقبول موثق (عدد يدوي)"), (5, 6, "قبلها مين"),
                      (7, 9, "سبب القبول"), (10, 10, "مفتوح"),
                      (11, 11, "مقبول محسوب")):
    if c2 > c1:
        ws.merge_cells(start_row=hr, start_column=c1, end_row=hr, end_column=c2)
    c = put(ws, hr, c1, label, fill=HEADER_FILL, font=WHITE_BOLD, align=CENTER)
PRE_TYPES = [("بدون حساب بنكي", "I"), ("صافي صفر أو سالب", "J"),
             ("حساب بنكي مكرر بين موظفين", "N"),
             ("تغير صافي معلم بدون تفسير", "M"),
             ("استقطاعات أكبر من الإجمالي", "L")]
PRE_SUM_FIRST = hr + 1
for i, (label, col) in enumerate(PRE_TYPES):
    r = PRE_SUM_FIRST + i
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    put(ws, r, 1, label, font=BOLD)
    put(ws, r, 3, f'=COUNTIF({col}{PRE_FIRST}:{col}{PRE_LAST},"نعم")',
        fill=BLUE, font=BOLD, align=CENTER)
    put(ws, r, 4, 0, fill=YELLOW, align=CENTER)
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
    put(ws, r, 5, None, fill=YELLOW)
    ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=9)
    put(ws, r, 7, None, fill=YELLOW)
    put(ws, r, 11, f'=MAX(0,MIN($C{r},IF(AND($E{r}<>"",$G{r}<>""),$D{r},0)))',
        fill=BLUE, align=CENTER)
    put(ws, r, 10, f"=$C{r}-$K{r}", fill=BLUE, font=BOLD, align=CENTER)
PRE_SUM_LAST = PRE_SUM_FIRST + len(PRE_TYPES) - 1
PRE_SUM_TOTAL = PRE_SUM_LAST + 1
ws.merge_cells(start_row=PRE_SUM_TOTAL, start_column=1,
               end_row=PRE_SUM_TOTAL, end_column=2)
put(ws, PRE_SUM_TOTAL, 1, "الإجمالي", fill=TOTAL_FILL, font=BOLD)
for col in (3, 4, 10, 11):
    L = get_column_letter(col)
    put(ws, PRE_SUM_TOTAL, col, f"=SUM({L}{PRE_SUM_FIRST}:{L}{PRE_SUM_LAST})",
        fill=BLUE, font=BOLD, align=CENTER)
# --- indicators + tie-out
ir = PRE_SUM_TOTAL + 2
put(ws, ir, 1, "مؤشرات رقابة قبل الصرف وفحص tie-out", fill=TOTAL_FILL, font=BOLD)
PRE_IND = [
    ("متحركين معلمين فوق حد التعليم",
     f'=COUNTIF({VAR}!$Q${PRE_FIRST}:$Q${PRE_LAST},"*فوق الحد*")', None),
    ("متحركين بدون تفسير", f"=$C${PRE_SUM_FIRST + 3}", None),
    ("استثناءات مفتوحة", f"=$J${PRE_SUM_TOTAL}", None),
    ("مقبولة موثقة", f"=$K${PRE_SUM_TOTAL}", None),
    ("جاهز للاعتماد", f'=IF($J${PRE_SUM_TOTAL}=0,"نعم","لا")', None),
    ("إجمالي التحويل البنكي", f"='تحويل بنكي'!F{BANK_TOTAL_ROW}", MONEY),
    ("إجمالي استثناءات التحويل", f"='تحويل بنكي'!E{BANK_EXC_ROW}", MONEY),
    ("صافي الكشف", f"={PAY}!O{PAY_TOTAL_ROW}", MONEY),
]
PRE_IND_FIRST = ir + 1
for i, (label, formula, fmt) in enumerate(PRE_IND):
    r = PRE_IND_FIRST + i
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    put(ws, r, 1, label, font=BOLD)
    put(ws, r, 3, formula, fill=BLUE, fmt=fmt, font=BOLD, align=CENTER)
PRE_CHECK_ROW = PRE_IND_FIRST + len(PRE_IND)
ws.merge_cells(start_row=PRE_CHECK_ROW, start_column=1,
               end_row=PRE_CHECK_ROW, end_column=2)
put(ws, PRE_CHECK_ROW, 1, "فرق الفحص (تحويل + استثناءات - صافي الكشف)",
    fill=TOTAL_FILL, font=BOLD)
put(ws, PRE_CHECK_ROW, 3,
    f"=ROUND($C${PRE_IND_FIRST + 5}+$C${PRE_IND_FIRST + 6}-$C${PRE_IND_FIRST + 7},2)",
    fill=BLUE, fmt=MONEY, font=BOLD, align=CENTER)
put(ws, PRE_CHECK_ROW, 4,
    f'=IF(ABS($C${PRE_CHECK_ROW})<0.005,"✓ صفر","⛔ فرق — راجع")',
    fill=BLUE, font=BOLD, align=CENTER)
note_row(ws, PRE_CHECK_ROW + 2, 15,
         "الحساب المطبع يحذف المسافات والشرطات ويكبر الحروف قبل مقارنة التكرار بـCOUNTIF، "
         "والحساب الفارغ لا يعد مكررا. بند الحساب المكرر يحسب مرة واحدة لكل حساب مكرر. "
         "القبول الموثق لا يحسب إلا بعدد مقبول واسم مسؤول وسبب قبول مكتوبين في الأعمدة الصفرا، "
         "واكتب سبب تغير الصافي في شيت مقارنة الفترات فيختفي بند التغير بدون تفسير. "
         "القبول لا يغير أرقام المرتب، ولا حساب لضرائب أو تأمينات اجتماعية في هذا الشيت.")
ws.freeze_panes = "C3"
ws.print_title_rows = "1:2"
ws.sheet_properties.tabColor = BURGUNDY
PRE = "'رقابة قبل الصرف'"


# ----------------------------------------------------------------- فحص الفروق
ws = sheet(wb, "فحص الفروق", [58, 20, 22])
title_row(ws, 1, 3, "فحص الفروق — الفرق لازم يساوي صفر قبل اعتماد الكشف")
header_row(ws, 2, ["الفحص", "الفرق", "الحالة"])
T = PAY_TOTAL_ROW
checks = [
    ("الإجمالي − الاستقطاعات − الصافي = صفر",
     f"={PAY}!J{T}-{PAY}!N{T}-{PAY}!O{T}"),
    ("مجموع صافي الفروع − إجمالي صافي الكشف = صفر",
     f"='ملخص فروع'!H{branch_total_row}-{PAY}!O{T}"),
    ("مجموع إجمالي الفروع − الإجمالي العام للكشف = صفر",
     f"='ملخص فروع'!C{branch_total_row}-{PAY}!J{T}"),
    ("مجموع صافي الأقسام − إجمالي صافي الكشف = صفر",
     f"='ملخص فروع'!H{dept_total_row}-{PAY}!O{T}"),
    ("مجموع سجل السلف والخصومات − استقطاعات الكشف = صفر",
     f"={LED}!G{LED_LAST + 1}-{PAY}!N{T}"),
    ("سلف السجل − سلف الكشف = صفر",
     f'=SUMIFS({LED}!G3:G{LED_LAST},{LED}!D3:D{LED_LAST},"سلفة",'
     f'{LED}!F3:F{LED_LAST},"معتمدة",{LED}!K3:K{LED_LAST},{PERIOD})-{PAY}!K{T}'),
    ("السلف المرحلة في السجل − المرحلة في الكشف = صفر",
     f'=SUMIFS({LED}!G3:G{LED_LAST},{LED}!D3:D{LED_LAST},"سلفة مرحلة",'
     f'{LED}!F3:F{LED_LAST},"معتمدة",{LED}!K3:K{LED_LAST},{PERIOD})-{PAY}!M{T}'),
    ("مبلغ طلبات مصروفة − مسدد − متبقي = صفر",
     "=SUMIFS('طلبات سلف واسترداد'!C3:C22,'طلبات سلف واسترداد'!D3:D22,\"مصروفة\")-SUMIFS('طلبات سلف واسترداد'!K3:K22,'طلبات سلف واسترداد'!D3:D22,\"مصروفة\")-SUMIFS('طلبات سلف واسترداد'!L3:L22,'طلبات سلف واسترداد'!D3:D22,\"مصروفة\")"),
    ("تحويل بنكي + استثناءات − صافي الكشف = صفر",
     f"='تحويل بنكي'!E{BANK_CHECK_ROW}"),
    ("تغير صافي المقارنة − (صافي حالي − صافي سابق) = صفر",
     f"='مقارنة الفترات'!O{VAR_TOTAL_ROW}-('مقارنة الفترات'!G{VAR_TOTAL_ROW}"
     f"-'مقارنة الفترات'!K{VAR_TOTAL_ROW})"),
    ("مجموع فئات الأعمار − متبقي جدول الأقساط = صفر",
     f"={CTRL}!C{AGING_TOTAL_ROW}-{CTRL}!I{INST_TOTAL_ROW}"),
    ("متبقي جدول الأقساط − مجموع أرصدة الموظفين = صفر",
     f"={CTRL}!I{INST_TOTAL_ROW}-{CTRL}!E{BAL_TOTAL_ROW}"),
    ("رقابة قبل الصرف tie-out: تحويل + استثناءات − صافي الكشف = صفر",
     f"={PRE}!C{PRE_CHECK_ROW}"),
    ("بنود استثناءات الرقابة − مفتوح − مقبول موثق = صفر",
     f"={PRE}!C{PRE_SUM_TOTAL}-{PRE}!J{PRE_SUM_TOTAL}-{PRE}!K{PRE_SUM_TOTAL}"),
    ("عدد موظفين الفروع − عدد موظفين الكشف = صفر",
     f"='ملخص فروع'!B{branch_total_row}-SUMPRODUCT(--({PAY}!A3:A{PAY_LAST}<>\"\"))"),
]
r = 3
for label, formula in checks:
    put(ws, r, 1, label)
    put(ws, r, 2, f"=ROUND({formula[1:]},2)", fill=BLUE, fmt=MONEY, font=BOLD, align=CENTER)
    put(ws, r, 3, f'=IF(ABS(B{r})<0.005,"✓ صفر","⛔ فرق — راجع")', fill=BLUE,
        font=BOLD, align=CENTER)
    r += 1
checks_last = r - 1
put(ws, r + 1, 1, "النتيجة العامة", fill=TOTAL_FILL, font=BOLD)
put(ws, r + 1, 3,
    f'=IF(COUNTIF(C3:C{checks_last},"✓ صفر")=COUNTA(C3:C{checks_last}),'
    f'"✓ كل فحوصات الفروق صفر","⛔ فيه فروق")', fill=BLUE, font=BOLD, align=CENTER)
note_row(ws, r + 3, 3, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = "2E7D5B"

wb.properties.creator = "Ahmed Ezzat Ahmed"
wb.properties.title = "PayrollDesk v6 — Payroll, Advances & Deductions Control"
wb.properties.description = ("Fictional SAMPLE payroll/advances workbook. Editable assumptions; "
                             "does not calculate statutory taxes or social insurance.")
wb.active = wb["شرح"]
fix_date_cells(wb)
wb.save(OUT)
print(f"Saved {OUT}: {len(wb.sheetnames)} sheets {wb.sheetnames}")
