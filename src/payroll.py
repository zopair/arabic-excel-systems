# -*- coding: utf-8 -*-
"""الملف الثالث: مسير الرواتب والأجور."""
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.chart import BarChart, Reference
from common import (new_wb, add_sheet, style, header, nav, section, table_header,
                    widths, kpi, clock, list_dv, num_dv, formula_dv, protect,
                    print_setup, NAVY, NAVY_2, LIGHT, INPUT, CALC, GREEN, RED,
                    YELLOW, WHITE, DARK, MUTED, FMT_MONEY, FMT_INT, FMT_PCT,
                    FMT_DATE, FMT_DATETIME)

HOME = "الرئيسية"
SET = "إعدادات_الرواتب"
PAY = "كشف_الرواتب_التفصيلي"
SLIP = "قسيمة_راتب_فردية"
SHEETS = [HOME, SET, PAY, SLIP]
NAV_LABEL = {HOME: "الرئيسية", SET: "الإعدادات", PAY: "الكشف", SLIP: "القسيمة"}

# نفس الموظفين التجريبيين لسهولة الربط بين الملفات
EMPLOYEES = [
    (501, "أحمد محمود السيد علي", "الإدارة", 12000),
    (502, "محمد عبد الرحمن النجار", "الحسابات", 8500),
    (503, "خالد سالم الطحاوي", "المبيعات", 6500),
    (504, "يوسف إبراهيم عبد العزيز", "المخازن", 6000),
    (505, "عمر حسين فؤاد الشريف", "الإدارة", 7000),
    (506, "فاطمة عبد الله رمضان", "الحسابات", 7500),
    (507, "هبة مصطفى حسين سالم", "المبيعات", 6200),
    (508, "رنا النجار سالم عبد الله", "الإدارة", 5800),
    (509, "سارة سالم يوسف النجار", "المخازن", 5900),
    (510, "ملك السيد إبراهيم فؤاد", "الحسابات", 6800),
    (511, "زياد فؤاد الشريف عمر", "المبيعات", 7200),
    (512, "نور الرحمن خالد حسين", "الإدارة", 6100),
]
DEPTS = ["الإدارة", "الحسابات", "المبيعات", "المخازن"]
R0, R1 = 7, 7 + len(EMPLOYEES) - 1   # صفوف كشف الرواتب

# مراجع خلايا الإعدادات
S_OT_DAY = "'%s'!$C$6" % SET     # معامل الإضافي النهاري
S_OT_NGT = "'%s'!$C$7" % SET     # معامل الإضافي الليلي/العطلات
S_LATE_F = "'%s'!$C$8" % SET     # معامل خصم دقيقة التأخير (من قيمة الدقيقة)
S_INS = "'%s'!$C$9" % SET        # نسبة التأمينات
S_TAX = "'%s'!$C$10" % SET       # نسبة الضريبة
S_WORK_D = "'%s'!$C$11" % SET    # أيام العمل بالشهر
S_WORK_H = "'%s'!$C$12" % SET    # ساعات العمل باليوم


def prng(col):
    return "'%s'!$%s$%d:$%s$%d" % (PAY, col, R0, col, R1)


def build_settings(ws):
    widths(ws, {"A": 34, "B": 40, "C": 14, "D": 30})
    section(ws, 4, "معادلات ونسب احتساب الرواتب (إدخال يدوي - تؤثر على الكشف والقسيمة فوراً)", 4)
    table_header(ws, 5, ["البند", "الوصف", "القيمة", "ملاحظات"], height=34)
    rows = [
        ("معامل الساعة الإضافية النهارية", "قيمة الساعة الإضافية النهارية = أجر الساعة × هذا المعامل", 1.5, '0.00', "المعتاد 1.5"),
        ("معامل الساعة الإضافية الليلية/العطلات", "قيمة الساعة الليلية أو في العطلات = أجر الساعة × هذا المعامل", 2.0, '0.00', "المعتاد 2"),
        ("معامل خصم دقيقة التأخير", "خصم الدقيقة = قيمة الدقيقة من الراتب × هذا المعامل", 1.0, '0.00', "1 = قيمة الدقيقة فقط"),
        ("نسبة التأمينات الاجتماعية", "تُخصم من الراتب الأساسي", 0.11, FMT_PCT, "حسب اللائحة"),
        ("نسبة الضريبة الشهرية", "تُخصم من إجمالي المستحق", 0.0, FMT_PCT, "صفر = بدون ضريبة"),
        ("أيام العمل في الشهر", "أساس احتساب أجر اليومية وأجر الساعة", 30, FMT_INT, "30 ثابتة أو الفعلية"),
        ("ساعات العمل في اليوم", "أساس احتساب أجر الساعة", 8, FMT_INT, "8 ساعات"),
    ]
    for i, (label, desc, val, fmt, note) in enumerate(rows):
        r = 6 + i
        style(ws.cell(row=r, column=1), label, bold=True, bg=LIGHT)
        style(ws.cell(row=r, column=2), desc, size=10, color=MUTED, bg=WHITE)
        style(ws.cell(row=r, column=3), val, bold=True, bg=INPUT, align="center",
              locked=False, fmt=fmt)
        style(ws.cell(row=r, column=4), note, size=10, color=MUTED, bg=WHITE,
              align="center")
        ws.row_dimensions[r].height = 30
    section(ws, 15, "معادلات أساسية مستخدمة في الكشف", 4)
    notes = [
        "أجر الساعة الأساسي = الراتب الأساسي ÷ أيام العمل ÷ ساعات العمل اليومية",
        "قيمة الإضافي = (ساعات نهارية × أجر الساعة × معامل نهاري) + (ساعات ليلية × أجر الساعة × معامل ليلي)",
        "خصم التأخير = دقائق التأخير × (أجر الساعة ÷ 60) × معامل خصم الدقيقة",
        "خصم الغياب = أيام الغياب × (الراتب الأساسي ÷ أيام العمل)",
        "صافي الراتب = إجمالي المستحق - إجمالي الاستقطاعات",
    ]
    for i, t in enumerate(notes):
        r = 16 + i
        ws.merge_cells("A%d:D%d" % (r, r))
        style(ws.cell(row=r, column=1), "• " + t, size=10, bg=CALC)
    print_setup(ws, landscape=False, title_rows="1:5")
    protect(ws)


def build_payroll(ws):
    widths(ws, {"A": 9, "B": 26, "C": 12, "D": 13, "E": 13, "F": 13, "G": 13,
                "H": 11, "I": 10, "J": 10, "K": 13, "L": 11, "M": 14, "N": 11,
                "O": 12, "P": 10, "Q": 12, "R": 11, "S": 12, "T": 11, "U": 14,
                "V": 15})
    section(ws, 4, "كشف الرواتب التفصيلي - الخلايا الصفراء إدخال، والزرقاء والخضراء محسوبة تلقائياً", 22)
    table_header(ws, 5, ["الكود", "الاسم", "القسم", "الراتب الأساسي", "بدل سكن",
                         "بدل انتقال", "بدل طبيعة عمل", "أجر الساعة", "إضافي نهاري (س)",
                         "إضافي ليلي (س)", "قيمة الإضافي", "مكافآت", "إجمالي المستحق",
                         "دقائق التأخير", "خصم التأخير", "أيام الغياب", "خصم الغياب",
                         "سلف", "تأمينات", "ضريبة", "إجمالي الاستقطاعات",
                         "صافي الراتب المستحق"], height=46)
    for i, (code, name, dept, base) in enumerate(EMPLOYEES):
        r = R0 + i
        style(ws.cell(row=r, column=1), code, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2), name, bg=INPUT, locked=False)
        style(ws.cell(row=r, column=3), dept, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=4), base, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
        for c, v in ((5, 800 + (i % 4) * 100), (6, 300 + (i % 3) * 50),
                     (7, 200 + (i % 5) * 60)):
            style(ws.cell(row=r, column=c), v, bg=INPUT, align="center", locked=False,
                  fmt=FMT_MONEY)
        style(ws.cell(row=r, column=8),
              "=ROUND(D%d/%s/%s,2)" % (r, S_WORK_D, S_WORK_H), bg=CALC, align="center",
              fmt=FMT_MONEY)
        style(ws.cell(row=r, column=9), (i * 3) % 9, bg=INPUT, align="center",
              locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=10), (i * 2) % 5, bg=INPUT, align="center",
              locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=11),
              "=ROUND(I%d*H%d*%s+J%d*H%d*%s,2)" % (r, r, S_OT_DAY, r, r, S_OT_NGT),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=12), 250 if i % 3 == 0 else 0, bg=INPUT,
              align="center", locked=False, fmt=FMT_MONEY)
        style(ws.cell(row=r, column=13), "=SUM(D%d:G%d)+K%d+L%d" % (r, r, r, r),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=14), (i * 11) % 45, bg=INPUT, align="center",
              locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=15),
              "=ROUND(N%d*(H%d/60)*%s,2)" % (r, r, S_LATE_F), bg=CALC, align="center",
              fmt=FMT_MONEY)
        style(ws.cell(row=r, column=16), i % 3, bg=INPUT, align="center",
              locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=17),
              "=ROUND(P%d*(D%d/%s),2)" % (r, r, S_WORK_D), bg=CALC, align="center",
              fmt=FMT_MONEY)
        style(ws.cell(row=r, column=18), 500 if i % 4 == 1 else 0, bg=INPUT,
              align="center", locked=False, fmt=FMT_MONEY)
        style(ws.cell(row=r, column=19), "=ROUND(D%d*%s,2)" % (r, S_INS), bg=CALC,
              align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=20), "=ROUND(M%d*%s,2)" % (r, S_TAX), bg=CALC,
              align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=21), "=SUM(O%d,Q%d:T%d)" % (r, r, r), bg=RED,
              align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=22), "=M%d-U%d" % (r, r), bold=True, bg=GREEN,
              align="center", fmt=FMT_MONEY)
    # صف الإجماليات
    tr = R1 + 1
    style(ws.cell(row=tr, column=1), "الإجمالي", bold=True, color=WHITE, bg=NAVY,
          align="center")
    ws.merge_cells(start_row=tr, start_column=1, end_row=tr, end_column=3)
    for c in list(range(4, 8)) + [11, 12, 13, 15, 17, 18, 19, 20, 21, 22]:
        col = chr(64 + c)
        style(ws.cell(row=tr, column=c), "=SUM(%s%d:%s%d)" % (col, R0, col, R1),
              bold=True, color=WHITE, bg=NAVY_2, align="center", fmt=FMT_MONEY)
    list_dv(ws, DEPTS, "C%d:C%d" % (R0, R1), title="القسم")
    num_dv(ws, "D%d:G%d" % (R0, R1), lo=0, hi=1000000)
    num_dv(ws, "I%d:J%d" % (R0, R1), lo=0, hi=200)
    num_dv(ws, "N%d:N%d" % (R0, R1), lo=0, hi=600, decimal=False)
    num_dv(ws, "P%d:P%d" % (R0, R1), lo=0, hi=31, decimal=False)
    ws.freeze_panes = "D6"
    print_setup(ws, title_rows="1:5", fit_w=2)
    protect(ws)


def build_slip(ws):
    widths(ws, {"A": 18, "B": 18, "C": 18, "D": 18, "E": 18, "F": 18})
    section(ws, 4, "قسيمة راتب فردية - اختر كود الموظف من القائمة المنسدلة", 6)
    style(ws.cell(row=5, column=1), "كود الموظف", bold=True, bg=LIGHT, align="center")
    style(ws.cell(row=5, column=2), 501, bold=True, bg=INPUT, align="center",
          locked=False, fmt=FMT_INT)
    formula_dv(ws, "%s!$A$%d:$A$%d" % (PAY, R0, R1), "B5")
    m = "MATCH($B$5,%s,0)" % prng("A")

    def idx(col):
        return "=IF($B$5=\"\",\"\",INDEX(%s,%s))" % (prng(col), m)

    ws.merge_cells("A7:F7")
    style(ws.cell(row=7, column=1), "قسيمة راتب", bold=True, size=20, color=WHITE,
          bg=NAVY, align="center")
    ws.row_dimensions[7].height = 40
    ws.merge_cells("A8:F8")
    style(ws.cell(row=8, column=1), "مسير الرواتب والأجور - مستند داخلي", size=11,
          color=WHITE, bg=NAVY_2, align="center")
    info = [("الكود", idx("A")), ("الاسم", idx("B")), ("القسم", idx("C"))]
    for i, (label, f) in enumerate(info):
        r = 10 + i
        style(ws.cell(row=r, column=1), label, bold=True, bg=LIGHT, align="center")
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        style(ws.cell(row=r, column=2), f, bg=CALC, align="center",
              fmt=FMT_INT if label == "الكود" else None)
    section(ws, 14, "الاستحقاقات", 3)
    earn = [("الراتب الأساسي", "D"), ("بدل السكن", "E"), ("بدل الانتقال", "F"),
            ("بدل طبيعة العمل", "G"), ("قيمة الإضافي", "K"), ("مكافآت", "L")]
    for i, (label, col) in enumerate(earn):
        r = 15 + i
        style(ws.cell(row=r, column=1), label, bg=WHITE, align="right")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        style(ws.cell(row=r, column=3), idx(col), bg=CALC, align="center",
              fmt=FMT_MONEY)
    r = 15 + len(earn)
    style(ws.cell(row=r, column=1), "إجمالي المستحق", bold=True, bg=NAVY_2,
          color=WHITE, align="right")
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    style(ws.cell(row=r, column=3), idx("M"), bold=True, bg=NAVY_2, color=WHITE,
          align="center", fmt=FMT_MONEY)
    section(ws, 14, "الاستقطاعات", 3, start_col=4)
    ded = [("خصم التأخير", "O"), ("خصم الغياب", "Q"), ("سلف", "R"),
           ("تأمينات", "S"), ("ضريبة", "T")]
    for i, (label, col) in enumerate(ded):
        r = 15 + i
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        style(ws.cell(row=r, column=4), label, bg=WHITE, align="right")
        style(ws.cell(row=r, column=6), idx(col), bg=RED, align="center",
              fmt=FMT_MONEY)
    r = 15 + len(ded)
    ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
    style(ws.cell(row=r, column=4), "إجمالي الاستقطاعات", bold=True, bg=NAVY_2,
          color=WHITE, align="right")
    style(ws.cell(row=r, column=6), idx("U"), bold=True, bg=NAVY_2, color=WHITE,
          align="center", fmt=FMT_MONEY)
    ws.merge_cells("A23:F23")
    style(ws.cell(row=23, column=1), "صافي الراتب المستحق للصرف", bold=True, size=15,
          color=WHITE, bg=NAVY, align="center")
    ws.row_dimensions[23].height = 30
    ws.merge_cells("A24:F24")
    style(ws.cell(row=24, column=1), idx("V"), bold=True, size=22, bg=GREEN,
          align="center", fmt=FMT_MONEY)
    ws.row_dimensions[24].height = 36
    style(ws.cell(row=26, column=1), "توقيع الموظف: ........................",
          size=10, color=MUTED, border=False)
    style(ws.cell(row=26, column=5), "يعتمد - الشؤون المالية: ................",
          size=10, color=MUTED, border=False)
    ws.merge_cells("A27:F27")
    style(ws.cell(row=27, column=1), '="تاريخ الطباعة: "&TEXT(NOW(),"yyyy/mm/dd hh:mm AM/PM")',
          size=9, color=MUTED, bg=LIGHT, align="center")
    print_setup(ws, landscape=False, area="A1:F28")
    protect(ws)


def build_home(ws):
    widths(ws, {c: 12 for c in "ABCDEFGHIJKL"})
    section(ws, 5, "لوحة مؤشرات الرواتب", 12)
    kpi(ws, 6, 1, "إجمالي بند الرواتب (المستحق)", "=SUM(%s)" % prng("M"),
        fmt=FMT_MONEY, span=3)
    kpi(ws, 6, 4, "إجمالي الإضافي", "=SUM(%s)" % prng("K"), fmt=FMT_MONEY, span=3)
    kpi(ws, 6, 7, "إجمالي الخصومات", "=SUM(%s)" % prng("U"), bg=RED, fmt=FMT_MONEY,
        span=3)
    kpi(ws, 6, 10, "صافي الرواتب المستحقة للصرف", "=SUM(%s)" % prng("V"), bg=GREEN,
        fmt=FMT_MONEY, span=3)
    clock(ws, 9, 9, span=4)
    section(ws, 9, "توزيع صافي الأجور حسب الأقسام", 7)
    table_header(ws, 10, ["القسم", "عدد الموظفين", "صافي الأجور"], start_col=1,
                 height=26)
    for i, d in enumerate(DEPTS):
        r = 11 + i
        style(ws.cell(row=r, column=1), d, bold=True, bg=LIGHT, align="center")
        style(ws.cell(row=r, column=2), "=COUNTIF(%s,$A%d)" % (prng("C"), r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=3), "=SUMIFS(%s,%s,$A%d)" % (prng("V"), prng("C"), r),
              bg=CALC, align="center", fmt=FMT_MONEY)
    ch = BarChart()
    ch.type = "col"
    ch.title = "صافي الأجور حسب الأقسام"
    ch.height = 7
    ch.width = 14
    data = Reference(ws, min_col=3, min_row=10, max_row=10 + len(DEPTS))
    cats = Reference(ws, min_col=1, min_row=11, max_row=10 + len(DEPTS))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.legend = None
    ws.add_chart(ch, "A16")
    section(ws, 32, "الانتقال السريع بين وحدات النظام", 12)
    targets = [s for s in SHEETS if s != HOME]
    for i, name in enumerate(targets):
        r = 33 + i // 3
        c = 1 + (i % 3) * 4
        cell = ws.cell(row=r, column=c)
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 3)
        style(cell, name.replace("_", " "), bold=True, size=11, color=WHITE, bg=NAVY_2,
              align="center")
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'%s'!A1" % name,
                                   display=name)
        ws.row_dimensions[r].height = 30
    print_setup(ws, landscape=True)
    protect(ws)


def build_payroll_wb(path):
    wb = new_wb()
    ws_home = add_sheet(wb, HOME)
    ws_set = add_sheet(wb, SET)
    ws_pay = add_sheet(wb, PAY)
    ws_slip = add_sheet(wb, SLIP)
    build_settings(ws_set)
    build_payroll(ws_pay)
    build_slip(ws_slip)
    build_home(ws_home)
    nav_links = [(NAV_LABEL[s], s) for s in SHEETS if s != HOME]
    for ws in wb.worksheets:
        if ws.title == HOME:
            continue
        header(ws, ws.title.replace("_", " "), "مسير الرواتب والأجور", 12)
        nav(ws, 3, [(NAV_LABEL[HOME], HOME)] + nav_links, 12)
    header(ws_home, "مسير الرواتب والأجور", "نظام احتساب الرواتب والاستحقاقات والخصومات", 12)
    nav(ws_home, 3, nav_links, 12)
    wb.save(path)
    return path
