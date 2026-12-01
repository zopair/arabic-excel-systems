# -*- coding: utf-8 -*-
"""الملف الثاني: كشف الحضور والانصراف الشهري."""
import datetime as dt
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import FormulaRule
from common import (new_wb, add_sheet, style, header, nav, section, table_header,
                    widths, kpi, clock, list_dv, num_dv, formula_dv, protect,
                    print_setup, NAVY, NAVY_2, LIGHT, INPUT, CALC, GREEN, RED,
                    YELLOW, WHITE, DARK, MUTED, FMT_MONEY, FMT_INT, FMT_PCT,
                    FMT_DATE, FMT_TIME, FMT_DATETIME)

HOME = "الرئيسية"
EMP = "بيانات_الموظفين"
LOG = "سجل_الحضور_اليومي"
SUMM = "الملخص_الشهري"
SHEETS = [HOME, EMP, LOG, SUMM]
NAV_LABEL = {HOME: "الرئيسية", EMP: "الموظفون", LOG: "السجل", SUMM: "الملخص"}

EMPLOYEES = [
    (501, "أحمد محمود السيد علي", "الإدارة", "مدير إداري"),
    (502, "محمد عبد الرحمن النجار", "الحسابات", "محاسب أول"),
    (503, "خالد سالم الطحاوي", "المبيعات", "مندوب مبيعات"),
    (504, "يوسف إبراهيم عبد العزيز", "المخازن", "أمين مخزن"),
    (505, "عمر حسين فؤاد الشريف", "الإدارة", "سكرتير تنفيذي"),
    (506, "فاطمة عبد الله رمضان", "الحسابات", "محاسبة"),
    (507, "هبة مصطفى حسين سالم", "المبيعات", "مسؤولة مبيعات"),
    (508, "رنا النجار سالم عبد الله", "الإدارة", "موظفة استقبال"),
    (509, "سارة سالم يوسف النجار", "المخازن", "أمينة مخزن"),
    (510, "ملك السيد إبراهيم فؤاد", "الحسابات", "مراجع حسابات"),
    (511, "زياد فؤاد الشريف عمر", "المبيعات", "مشرف مبيعات"),
    (512, "نور الرحمن خالد حسين", "الإدارة", "موظف شؤون إدارية"),
]
E0, E1 = 6, 6 + len(EMPLOYEES) - 1          # صفوف جدول الموظفين
NDAYS = 31
L0 = 6                                       # أول صف في السجل
L1 = L0 + len(EMPLOYEES) * NDAYS - 1         # آخر صف في السجل

STATUSES = ["حاضر", "غائب", "إجازة اعتيادية", "إجازة مرضية", "مأمورية"]
MONTHS = ["يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", "يوليو",
          "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر"]


def erng(col):
    return "'%s'!$%s$%d:$%s$%d" % (EMP, col, E0, col, E1)


def lrng(col):
    return "'%s'!$%s$%d:$%s$%d" % (LOG, col, L0, col, L1)


def build_employees(ws):
    widths(ws, {"A": 10, "B": 30, "C": 16, "D": 20, "E": 14, "F": 14, "G": 14})
    section(ws, 4, "بيانات الموظفين ومواعيد العمل الرسمية (إدخال يدوي)", 7)
    table_header(ws, 5, ["الكود", "الاسم", "القسم", "المسمى الوظيفي",
                         "وقت الحضور المقرر", "وقت الانصراف المقرر",
                         "فترة السماح (دقائق)"], height=40)
    for i, (code, name, dept, job) in enumerate(EMPLOYEES):
        r = E0 + i
        style(ws.cell(row=r, column=1), code, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=2), name, bg=INPUT, locked=False)
        style(ws.cell(row=r, column=3), dept, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=4), job, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=5), dt.time(8, 0), bg=INPUT, align="center",
              locked=False, fmt=FMT_TIME)
        style(ws.cell(row=r, column=6), dt.time(15, 0), bg=INPUT, align="center",
              locked=False, fmt=FMT_TIME)
        style(ws.cell(row=r, column=7), 10, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
    list_dv(ws, ["الإدارة", "الحسابات", "المبيعات", "المخازن"], "C%d:C%d" % (E0, E1),
            title="القسم")
    num_dv(ws, "G%d:G%d" % (E0, E1), lo=0, hi=120, decimal=False)
    print_setup(ws, landscape=False, title_rows="1:5")
    protect(ws)


def build_log(ws):
    widths(ws, {"A": 10, "B": 28, "C": 8, "D": 13, "E": 11, "F": 15, "G": 12,
                "H": 12, "I": 12, "J": 12})
    section(ws, 4, "سجل الحضور اليومي - تُحدَّث التواريخ وأيام الأسبوع تلقائياً من اختيار الشهر والسنة في الرئيسية", 10)
    table_header(ws, 5, ["الكود", "الاسم", "اليوم", "التاريخ", "يوم الأسبوع",
                         "الحالة", "الحضور الفعلي", "الانصراف الفعلي",
                         "دقائق التأخير", "ساعات العمل"], height=40)
    m = "'%s'!$B$10" % HOME          # رقم الشهر
    y = "'%s'!$D$10" % HOME          # السنة
    r = L0
    for i, (code, name, dept, job) in enumerate(EMPLOYEES):
        for day in range(1, NDAYS + 1):
            date_f = ('=IF($C%d>DAY(EOMONTH(DATE(%s,%s,1),0)),"",DATE(%s,%s,$C%d))'
                      % (r, y, m, y, m, r))
            style(ws.cell(row=r, column=1), code, bg=LIGHT, align="center", fmt=FMT_INT)
            style(ws.cell(row=r, column=2),
                  "=VLOOKUP($A%d,'%s'!$A$%d:$B$%d,2,0)" % (r, EMP, E0, E1),
                  bg=CALC, align="right")
            style(ws.cell(row=r, column=3), day, bg=LIGHT, align="center", fmt=FMT_INT)
            style(ws.cell(row=r, column=4), date_f, bg=CALC, align="center", fmt=FMT_DATE)
            style(ws.cell(row=r, column=5),
                  ('=IF($D%d="","",CHOOSE(WEEKDAY($D%d,2),"الإثنين","الثلاثاء","الأربعاء",'
                   '"الخميس","الجمعة","السبت","الأحد"))') % (r, r),
                  bg=CALC, align="center")
            # الحالة + الأوقات الفعلية (إدخال)
            wkd = dt.date(2026, 12, day).weekday()      # بيانات تجريبية لشهر ديسمبر 2026
            status, tin, tout = "", None, None
            if wkd not in (4, 5):                        # الجمعة والسبت عطلة
                if i % 12 == 2 and day in (7, 14):
                    status = "غائب"
                elif i % 12 == 5 and day in (9, 10, 15):
                    status = "إجازة اعتيادية"
                elif i % 12 == 7 and day == 16:
                    status = "إجازة مرضية"
                elif i % 12 == 8 and day == 3:
                    status = "مأمورية"
                else:
                    status = "حاضر"
                    late = (i * 7 + day * 13) % 25       # 0-24 دقيقة تأخير
                    tin = dt.time(8, late)
                    tout = dt.time(15, (i * 5 + day * 3) % 30)
            style(ws.cell(row=r, column=6), status if status else None, bg=INPUT,
                  align="center", locked=False)
            style(ws.cell(row=r, column=7), tin, bg=INPUT, align="center",
                  locked=False, fmt=FMT_TIME)
            style(ws.cell(row=r, column=8), tout, bg=INPUT, align="center",
                  locked=False, fmt=FMT_TIME)
            style(ws.cell(row=r, column=9),
                  ('=IF(OR($D%d="",$F%d<>"حاضر",$G%d=""),"",MAX(0,ROUND(($G%d-VLOOKUP($A%d,'
                   "'%s'!$A$%d:$G$%d,5,0))*1440,0)-VLOOKUP($A%d,'%s'!$A$%d:$G$%d,7,0)))"
                   % (r, r, r, r, r, EMP, E0, E1, r, EMP, E0, E1)),
                  bg=CALC, align="center", fmt=FMT_INT)
            style(ws.cell(row=r, column=10),
                  '=IF(OR($D%d="",$F%d<>"حاضر",$G%d="",$H%d=""),"",ROUND(($H%d-$G%d)*24,2))'
                  % (r, r, r, r, r, r),
                  bg=CALC, align="center", fmt='0.00')
            r += 1
    list_dv(ws, STATUSES, "F%d:F%d" % (L0, L1), title="حالة الدوام")
    # تلوين الجمعة والسبت
    ws.conditional_formatting.add(
        "A%d:J%d" % (L0, L1),
        FormulaRule(formula=["AND($D%d<>\"\",WEEKDAY($D%d,2)>=5)" % (L0, L0)],
                    fill=PatternFill("solid", start_color=YELLOW, end_color=YELLOW)))
    ws.freeze_panes = "A6"
    print_setup(ws, title_rows="1:5", fit_w=1)
    protect(ws)


def build_summary(ws):
    widths(ws, {"A": 10, "B": 28, "C": 13, "D": 11, "E": 11, "F": 13, "G": 13,
                "H": 12, "I": 13, "J": 13, "K": 14})
    section(ws, 4, "الملخص الشهري لكل موظف - يُحسب تلقائياً من سجل الحضور", 11)
    table_header(ws, 5, ["الكود", "الاسم", "أيام العمل المفترضة", "أيام الحضور",
                         "أيام الغياب", "إجازات اعتيادية", "إجازات مرضية",
                         "مأموريات", "دقائق التأخير", "ساعات التأخير",
                         "ساعات العمل الفعلية"], height=44)
    m = "'%s'!$B$10" % HOME
    y = "'%s'!$D$10" % HOME
    for i in range(len(EMPLOYEES)):
        r = 6 + i
        code = "$A%d" % r
        style(ws.cell(row=r, column=1), EMPLOYEES[i][0], bg=LIGHT, align="center",
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2),
              "=VLOOKUP(%s,'%s'!$A$%d:$B$%d,2,0)" % (code, EMP, E0, E1),
              bg=CALC, align="right")
        style(ws.cell(row=r, column=3),
              "=NETWORKDAYS.INTL(DATE(%s,%s,1),EOMONTH(DATE(%s,%s,1),0),\"0000110\")"
              % (y, m, y, m), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=4),
              "=COUNTIFS(%s,%s,%s,\"حاضر\",%s,\">0\")" % (lrng("A"), code, lrng("F"), lrng("D")),
              bg=GREEN, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=5),
              "=COUNTIFS(%s,%s,%s,\"غائب\",%s,\">0\")" % (lrng("A"), code, lrng("F"), lrng("D")),
              bg=RED, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=6),
              "=COUNTIFS(%s,%s,%s,\"إجازة اعتيادية\",%s,\">0\")" % (lrng("A"), code, lrng("F"), lrng("D")),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=7),
              "=COUNTIFS(%s,%s,%s,\"إجازة مرضية\",%s,\">0\")" % (lrng("A"), code, lrng("F"), lrng("D")),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=8),
              "=COUNTIFS(%s,%s,%s,\"مأمورية\",%s,\">0\")" % (lrng("A"), code, lrng("F"), lrng("D")),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=9),
              "=SUMIFS(%s,%s,%s,%s,\">0\")" % (lrng("I"), lrng("A"), code, lrng("D")),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=10), "=ROUND(I%d/60,2)" % r, bg=CALC,
              align="center", fmt='0.00')
        style(ws.cell(row=r, column=11),
              "=SUMIFS(%s,%s,%s,%s,\">0\")" % (lrng("J"), lrng("A"), code, lrng("D")),
              bg=CALC, align="center", fmt='0.00')
    print_setup(ws, title_rows="1:5")
    protect(ws)


def build_home(ws):
    widths(ws, {c: 12 for c in "ABCDEFGHIJKL"})
    section(ws, 5, "لوحة المؤشرات الشهرية", 12)
    kpi(ws, 6, 1, "عدد الموظفين", "=COUNTA(%s)" % erng("A"), fmt=FMT_INT, span=3)
    kpi(ws, 6, 4, "أيام العمل بالشهر",
        "=NETWORKDAYS.INTL(DATE($D$10,$B$10,1),EOMONTH(DATE($D$10,$B$10,1),0),\"0000110\")",
        fmt=FMT_INT, span=3)
    kpi(ws, 6, 7, "إجمالي أيام الغياب", "=COUNTIFS(%s,\"غائب\",%s,\">0\")" % (lrng("F"), lrng("D")),
        bg=RED, fmt=FMT_INT, span=3)
    kpi(ws, 6, 10, "نسبة الانضباط",
        "=IFERROR(COUNTIFS(%s,\"حاضر\",%s,\">0\")/(COUNTIFS(%s,\"حاضر\",%s,\">0\")+COUNTIFS(%s,\"غائب\",%s,\">0\")),0)"
        % (lrng("F"), lrng("D"), lrng("F"), lrng("D"), lrng("F"), lrng("D")), bg=GREEN, fmt=FMT_PCT, span=3)
    section(ws, 9, "اختيار الشهر والسنة - يحدِّث السجل والملخص تلقائياً", 7)
    style(ws.cell(row=10, column=1), "الشهر (رقم 1-12)", bold=True, bg=LIGHT,
          align="center")
    style(ws.cell(row=10, column=2), 12, bg=INPUT, align="center", locked=False,
          fmt=FMT_INT)
    num_dv(ws, "B10", lo=1, hi=12, decimal=False)
    style(ws.cell(row=10, column=3), "السنة", bold=True, bg=LIGHT, align="center")
    style(ws.cell(row=10, column=4), 2026, bg=INPUT, align="center", locked=False,
          fmt='0')
    num_dv(ws, "D10", lo=2020, hi=2100, decimal=False)
    style(ws.cell(row=10, column=5), "الشهر المختار", bold=True, bg=LIGHT,
          align="center")
    ws.merge_cells("E10:G10")
    style(ws.cell(row=10, column=5),
          '=INDEX({"يناير","فبراير","مارس","أبريل","مايو","يونيو","يوليو","أغسطس",'
          '"سبتمبر","أكتوبر","نوفمبر","ديسمبر"},$B$10)&" "&$D$10',
          bold=True, size=13, color=NAVY, bg=CALC, align="center")
    clock(ws, 9, 9, span=4)
    section(ws, 13, "الانتقال السريع بين وحدات النظام", 12)
    targets = [s for s in SHEETS if s != HOME]
    for i, name in enumerate(targets):
        r = 14 + i // 3
        c = 1 + (i % 3) * 4
        cell = ws.cell(row=r, column=c)
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 3)
        style(cell, name.replace("_", " "), bold=True, size=11, color=WHITE, bg=NAVY_2,
              align="center")
        from openpyxl.worksheet.hyperlink import Hyperlink
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'%s'!A1" % name,
                                   display=name)
        ws.row_dimensions[r].height = 30
    print_setup(ws, landscape=True)
    protect(ws)


def build_attendance(path):
    wb = new_wb()
    ws_home = add_sheet(wb, HOME)
    ws_emp = add_sheet(wb, EMP)
    ws_log = add_sheet(wb, LOG)
    ws_summ = add_sheet(wb, SUMM)
    build_employees(ws_emp)
    build_log(ws_log)
    build_summary(ws_summ)
    build_home(ws_home)
    nav_links = [(NAV_LABEL[s], s) for s in SHEETS if s != HOME]
    for ws in wb.worksheets:
        if ws.title == HOME:
            continue
        header(ws, ws.title.replace("_", " "), "كشف الحضور والانصراف الشهري", 11)
        nav(ws, 3, [(NAV_LABEL[HOME], HOME)] + nav_links, 11)
    header(ws_home, "كشف الحضور والانصراف الشهري", "نظام تتبع دوام الموظفين - شهر كامل قابل للاختيار", 12)
    nav(ws_home, 3, nav_links, 12)
    wb.save(path)
    return path
