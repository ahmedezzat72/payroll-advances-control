#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PayrollDesk v3 — Payroll, Advances & Deductions Control (real-use, SAMPLE seed)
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
# (code, name, branch, department, job, base, work_days, bonus, overtime)
EMPLOYEES = [
    ("E01", "كريم سامي", "الفرع الرئيسي", "التشغيل", "مشرف تشغيل", 14000, 30, 1000, 600),
    ("E02", "منى خالد", "الفرع الرئيسي", "المبيعات", "مسؤول مبيعات", 11000, 28, 1500, 0),
    ("E03", "عمر فاروق", "الفرع الرئيسي", "الإدارة", "محاسب مساعد", 12000, 30, 0, 400),
    ("E04", "سارة نبيل", "الفرع الرئيسي", "الخدمات المساندة", "مسؤول خدمة عملاء", 9000, 26, 500, 300),
    ("E05", "يوسف عادل", "فرع الشمال", "التشغيل", "فني تشغيل", 10000, 30, 800, 900),
    ("E06", "هبة مصطفى", "فرع الشمال", "المبيعات", "مسؤول مبيعات", 10500, 29, 1200, 0),
    ("E07", "طارق حسن", "فرع الشمال", "التشغيل", "عامل تشغيل", 7500, 24, 0, 500),
    ("E08", "ندى وليد", "فرع الشمال", "الإدارة", "إداري", 9500, 30, 600, 0),
    ("E09", "محمود رجب", "فرع الجنوب", "التشغيل", "مشرف وردية", 13000, 30, 1000, 700),
    ("E10", "ريم أشرف", "فرع الجنوب", "المبيعات", "مسؤول مبيعات", 10800, 27, 900, 200),
    ("E11", "خالد منصور", "فرع الجنوب", "الخدمات المساندة", "أمين مخزن", 8500, 30, 0, 350),
    ("E12", "دينا سمير", "فرع الجنوب", "الإدارة", "مسؤول موارد بشرية مساعد", 11500, 25, 700, 0),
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


wb = Workbook()

# --------------------------------------------------------------------- شرح
ws = sheet(wb, "شرح", [26, 95], first=True)
title_row(ws, 1, 2, "PayrollDesk — التحكم في المرتبات والسلف والخصومات | SAMPLE")
rows = [
    ("إيه ده؟", "نظام Excel تجريبي لإدارة كشف مرتبات شهري: أساسي متناسب مع أيام العمل، مكافآت وأوفرتايم، "
                "وسجل سلف وخصومات وسلف مرحلة — بما فيها السلفة اللي اتاخدت من فرع غير فرع الموظف (عابرة للفروع)."),
    ("البيانات", "كل الأسماء والمرتبات والسلف خيالية SAMPLE للعرض والتعلم فقط — ليست بيانات شركة حقيقية."),
    ("الألوان", "أصفر = خانة إدخال تعدّلها إنت. أزرق = معادلة محسوبة، ما تكتبش فوقها."),
    ("طريقة الحساب", "المتناسب = الأساسي × أيام العمل ÷ الأيام القياسية | الإجمالي = المتناسب + مكافأة + أوفرتايم | "
                      "الاستقطاعات = سلف + خصومات + سلف مرحلة | الصافي = الإجمالي − الاستقطاعات."),
    ("تبدأ منين؟", "1) راجع الافتراضات في شيت «إعدادات». 2) عدّل الموظفين في «موظفون». "
                   "3) سجّل كل سلفة/خصم بسطر في «سلف وخصومات». 4) راجع «كشف مرتبات» و«ملخص فروع». "
                   "5) اتأكد إن كل فحوصات «فحوصات» بصفر قبل اعتماد الكشف."),
    ("السلفة العابرة للفروع", "لو فرع الصرف مختلف عن فرع الموظف، القيد بيتعلّم تلقائيًا «عابرة للفروع» "
                              "عشان التسوية بين الفروع تبقى واضحة."),
    ("السلفة المرحلة", "سلفة من شهر سابق لسه ما اتخصمتش: سجّلها بنوع «سلفة مرحلة» وهتتخصم من صافي الشهر الحالي."),
    ("تنبيهات", "صافي سالب، أو سلف عدّت نسبة التحذير من الأساسي (قابلة للتعديل في الإعدادات) — بتظهر في عمود التنبيه."),
    ("شهر جديد", "غيّر «فترة المرتبات» في شيت «إعدادات» لشهر جديد (YYYY-MM)، عدّل أيام العمل/المكافآت/الأوفرتايم، "
                 "وسجّل قيود الشهر بتاريخها — الكشف يحسب قيود الفترة المختارة فقط."),
    ("v3 طلبات سلف واسترداد (2026-12-27)", "طلب باعتماد مدير ثم مالية باسمين مختلفين وصرف منفصل وجدول اقساط وحارس صافي بسياسة داخلية قابلة للتعديل. النسب ليست حكما قانونيا."),
    ("v2 للاستخدام الفعلي (2026-12-27)", "حالة اعتماد لكل قيد (معتمدة/بانتظار الاعتماد/مرفوضة — المعتمدة فقط تُخصم)، "
                 "نوع فرعي (غياب/تأخير/جزاء/سلفة طارئة)، وفترة مرتبات. في تطبيق الويب: بداية فارغة أو SAMPLE اختياري، "
                 "استيراد Excel/CSV بمعاينة وأخطاء مرقمة، نسخة JSON احتياطية، دليل استخدام، قسائم جماعية وكشف موظف."),
    ("بياناتك الفعلية", "امسح صفوف SAMPLE الصفرا وابدأ ببياناتك، أو استخدم تطبيق الويب من الرابط الحي. "
                 "البيانات المحلية في المتصفح غير مضمونة الحفظ — نزّل نسخة JSON بانتظام."),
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
put(ws, 3, 3, "الأساسي المتناسب = الأساسي × أيام العمل ÷ هذا الرقم.")
put(ws, 4, 1, "نسبة تحذير السلف من المرتب الأساسي (%)", font=BOLD)
put(ws, 4, 2, ADVANCE_WARN_PCT, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 4, 3, "لو سلف الموظف عدّت النسبة دي من أساسيه بيظهر تنبيه في كشف المرتبات.")
put(ws, 5, 1, "فترة المرتبات (YYYY-MM)", font=BOLD)
put(ws, 5, 2, "2026-12", fill=YELLOW, align=CENTER)
put(ws, 5, 3, "الكشف يحسب القيود المعتمدة في هذه الفترة فقط (الفترة تُشتق من تاريخ القيد).")
put(ws, 6, 1, "سقف استرداد السلفة من الاساسي شهريا (%) سياسة داخلية", font=BOLD)
put(ws, 6, 2, 50, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 6, 3, "حارس الصافي لا يسمح باسترداد شهري فوق النسبة دي من الاساسي.")
put(ws, 7, 1, "الحد الادنى للصافي من الاجمالي (%) سياسة داخلية", font=BOLD)
put(ws, 7, 2, 20, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 7, 3, "الاسترداد المسموح لا ينزل بالصافي تحت النسبة دي من الاجمالي، والباقي مرحل.")
put(ws, 8, 1, "حد طلب السلفة من الاساسي (%) سياسة داخلية", font=BOLD)
put(ws, 8, 2, 100, fill=YELLOW, fmt='0.00', align=CENTER)
put(ws, 8, 3, "تنبيه عند تجاوز الطلب مع السلف المفتوحة للحد ده. ليست نسبا قانونية.")
note_row(ws, 10, 3, "دي افتراضات تشغيلية بتاعتك — غيّرها وهتتطبق على كل المعادلات فورًا.")
note_row(ws, 11, 3, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = GOLD
STD = "إعدادات!$B$3"      # standard days
WARN = "إعدادات!$B$4"     # advance warning %
PERIOD = "إعدادات!$B$5"   # payroll period YYYY-MM
CAP = "إعدادات!$B$6"
FLOOR = "إعدادات!$B$7"

# ------------------------------------------------------------------ موظفون
ws = sheet(wb, "موظفون", [10, 22, 18, 18, 26, 16, 13, 14, 14])
title_row(ws, 1, 9, "سجل الموظفين — أسماء ومرتبات خيالية SAMPLE (الأصفر إدخال)")
header_row(ws, 2, ["الكود", "الاسم (SAMPLE)", "الفرع", "القسم", "الوظيفة",
                   "الأساسي الشهري", "أيام العمل", "مكافأة", "أوفرتايم"])
for i in range(EMP_ROWS):
    r = 3 + i
    vals = EMPLOYEES[i] if i < len(EMPLOYEES) else ("", "", "", "", "", "", "", "", "")
    for c, v in enumerate(vals, 1):
        fmt = MONEY if c in (6, 8, 9) else ('0.00' if c == 7 else None)
        put(ws, r, c, v if v != "" else None, fill=YELLOW, fmt=fmt,
            align=CENTER if c in (1, 7) else RIGHT)
ws.auto_filter.ref = f"A2:I{2 + EMP_ROWS}"
ws.freeze_panes = "A3"
ws.print_title_rows = "1:2"
note_row(ws, 3 + EMP_ROWS + 1, 9, "صفوف صفرا فاضية جاهزة لموظفين إضافيين — املأ الكود والبيانات وهتظهر في كشف المرتبات تلقائيًا.")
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
    put(ws, r, 11, f'=IF($A{r}="","",LEFT($A{r},7))', fill=BLUE, align=CENTER)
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
note_row(ws, tr + 2, 12, "النوع: سلفة / خصم / سلفة مرحلة. الحالة: معتمدة تُخصم، بانتظار الاعتماد/مرفوضة لا تُخصم. لو فرع الصرف غير فرع الموظف "
                        "القيد بيتعلّم «عابرة للفروع» للتسوية بين الفروع.")
ws.sheet_properties.tabColor = BURGUNDY

# --------------------------------------------------------------- كشف مرتبات
ws = sheet(wb, "كشف مرتبات", [10, 20, 16, 16, 13, 10, 14, 11, 11, 14, 12, 11, 11, 15, 14, 30])
title_row(ws, 1, 16, "كشف مرتبات الشهر — SAMPLE (كل القيم بالجنيه، الأزرق معادلات حية)")
header_row(ws, 2, ["الكود", "الاسم", "الفرع", "القسم", "الأساسي", "أيام العمل",
                   "الأساسي المتناسب", "مكافأة", "أوفرتايم", "الإجمالي",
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
        f'IF($K{r}>$E{r}*{WARN}/100,"⚠ السلف عدّت حد التحذير","✓ سليم")))',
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
note_row(ws, r + 2, 8, "مجموع الفروع ومجموع الأقسام لازم يساووا إجمالي كشف المرتبات — الفروق في شيت «فحوصات».")
ws.sheet_properties.tabColor = PLUM


# ------------------------------------------------------- طلبات سلف واسترداد v3
ws = sheet(wb, "طلبات سلف واسترداد", [11,20,14,20,16,16,16,14,14,14,14,14,14,14,14])
title_row(ws, 1, 15, "طلبات السلف وجدول الاسترداد وحارس الصافي v3 — SAMPLE وسياسة داخلية قابلة للتعديل")
header_row(ws, 2, ["كود الموظف","الاسم","مبلغ السلفة","الحالة","مقدم الطلب","اعتماد المدير",
                   "اعتماد المالية","بداية الاسترداد","عدد الاقساط","القسط الشهري","المسدد",
                   "المتبقي","مستحق الفترة","مسموح الحارس","مرحل"])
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
note_row(ws,24,15,"حارس الصافي سياسة داخلية قابلة للتعديل من الاعدادات وليس حسابا قانونيا. المسموح يطبق كقيد سلفة معتمد في تطبيق الويب والمرحل يبقى في الجدول.")
ws.sheet_properties.tabColor=BURGUNDY

# ----------------------------------------------------------------- فحوصات
ws = sheet(wb, "فحوصات", [58, 20, 22])
title_row(ws, 1, 3, "فحوصات التوازن — الفرق لازم يساوي صفر قبل اعتماد الكشف")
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
    f'"✓ كل الفحوصات صفر","⛔ فيه فروق")', fill=BLUE, font=BOLD, align=CENTER)
note_row(ws, r + 3, 3, DISCLAIMER, font=Font(name="Calibri", size=11, bold=True, color="B3261E"))
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = "2E7D5B"

wb.properties.creator = "Ahmed Ezzat Ahmed"
wb.properties.title = "PayrollDesk v3 — Payroll, Advances & Deductions Control"
wb.properties.description = ("Fictional SAMPLE payroll/advances workbook. Editable assumptions; "
                             "does not calculate statutory taxes or social insurance.")
wb.active = wb["شرح"]
wb.save(OUT)
print(f"Saved {OUT}: {len(wb.sheetnames)} sheets {wb.sheetnames}")
