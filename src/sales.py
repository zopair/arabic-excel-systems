# -*- coding: utf-8 -*-
"""الملف الرابع: نظام إدارة المبيعات."""
import datetime as dt
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.chart import BarChart, Reference
from common import (new_wb, add_sheet, style, header, nav, section, table_header,
                    widths, kpi, clock, list_dv, num_dv, formula_dv, protect,
                    print_setup, NAVY, NAVY_2, LIGHT, INPUT, CALC, GREEN, RED,
                    YELLOW, WHITE, DARK, MUTED, FMT_MONEY, FMT_INT, FMT_PCT,
                    FMT_DATE, FMT_DATETIME)

HOME = "الرئيسية"
BASE = "قاعدة_العملاء_والأصناف"
LOG = "سجل_فواتير_المبيعات"
STMT = "كشف_حساب_عميل"
SHEETS = [HOME, BASE, LOG, STMT]
NAV_LABEL = {HOME: "الرئيسية", BASE: "القاعدة", LOG: "الفواتير", STMT: "كشف الحساب"}

VAT = 0.14

ITEMS = [
    (1001, "طابعة ليزر مكتبية", 3200, 4200),
    (1002, "ورق تصوير A4 (كرتونة)", 850, 1100),
    (1003, "حبر طابعة أصلي", 450, 620),
    (1004, "جهاز لابتوب اقتصادي", 14500, 17800),
    (1005, "شاشة كمبيوتر 24 بوصة", 3800, 4750),
    (1006, "لوحة مفاتيح وماوس", 320, 480),
    (1007, "كرسي مكتب دوار", 1900, 2600),
    (1008, "مكتب خشبي 120 سم", 2600, 3500),
    (1009, "دولاب حفظ ملفات", 3100, 4100),
    (1010, "آلة حاسبة مكتبية", 180, 260),
    (1011, "دفاتر محاسبة (طقم)", 240, 350),
    (1012, "أقلام ومستلزمات (طقم)", 150, 230),
]
CUSTOMERS = [
    (201, "شركة النيل للتجارة", "01001234567", 50000),
    (202, "مؤسسة الأمل التعليمية", "01112345678", 30000),
    (203, "مكتب المستقبل للمحاسبة", "01223456789", 25000),
    (204, "مدارس المروة الخاصة", "01034567890", 40000),
    (205, "شركة الدلتا للمقاولات", "01145678901", 60000),
    (206, "مستشفى السلام التخصصي", "01256789012", 80000),
    (207, "مصنع الوفاء للبلاستيك", "01067890123", 35000),
    (208, "شركة قناة السويس للخدمات", "01178901234", 45000),
]
I0, I1 = 6, 6 + len(ITEMS) - 1           # جدول الأصناف
C0 = I1 + 4                            # صف رأس جدول العملاء
CD0, CD1 = C0 + 1, C0 + len(CUSTOMERS)  # صفوف بيانات العملاء
L0, L1 = 6, 6 + 60 - 1                 # سجل الفواتير: 60 صفاً (40 تجريبية + 20 احتياطية)
DEMO_ROWS = 40


def irng(col):
    return "'%s'!$%s$%d:$%s$%d" % (BASE, col, I0, col, I1)


def crng(col):
    return "'%s'!$%s$%d:$%s$%d" % (BASE, col, CD0, col, CD1)


def lrng(col):
    return "'%s'!$%s$%d:$%s$%d" % (LOG, col, L0, col, L1)


def build_base(ws):
    widths(ws, {"A": 11, "B": 26, "C": 13, "D": 13, "E": 4, "F": 11, "G": 26,
                "H": 15, "I": 14})
    section(ws, 4, "جدول الأصناف (إدخال يدوي)", 4)
    table_header(ws, 5, ["كود الصنف", "اسم الصنف", "سعر التكلفة", "سعر البيع"],
                 height=30)
    for i, (code, name, cost, price) in enumerate(ITEMS):
        r = I0 + i
        style(ws.cell(row=r, column=1), code, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2), name, bg=INPUT, locked=False)
        style(ws.cell(row=r, column=3), cost, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
        style(ws.cell(row=r, column=4), price, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
    section(ws, C0 - 1, "جدول العملاء (إدخال يدوي)", 4)
    table_header(ws, C0, ["كود العميل", "اسم العميل", "الهاتف", "الحد الائتماني"],
                 height=30)
    for i, (code, name, phone, limit) in enumerate(CUSTOMERS):
        r = CD0 + i
        style(ws.cell(row=r, column=1), code, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2), name, bg=INPUT, locked=False)
        style(ws.cell(row=r, column=3), phone, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=4), limit, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
    C0g, C1g = CD0, CD1
    section(ws, C0 - 1, "ملاحظة: تظهر هذه الجداول في القوائم المنسدلة لسجل الفواتير وكشف الحساب", 4, start_col=6)
    print_setup(ws, landscape=False, title_rows="1:5")
    protect(ws)


def build_log(ws):
    widths(ws, {"A": 11, "B": 12, "C": 11, "D": 24, "E": 11, "F": 24, "G": 12,
                "H": 9, "I": 14, "J": 10, "K": 13, "L": 12, "M": 14, "N": 12,
                "O": 12, "P": 12, "Q": 14})
    section(ws, 4, "سجل فواتير المبيعات - الأسعار والأسماء تُجلب تلقائياً بمجرد اختيار الكود", 17)
    table_header(ws, 5, ["رقم الفاتورة", "التاريخ", "كود العميل", "اسم العميل",
                         "كود الصنف", "اسم الصنف", "سعر البيع", "الكمية",
                         "الإجمالي قبل الخصم", "الخصم", "بعد الخصم", "ضريبة 14%",
                         "الإجمالي النهائي", "طريقة الدفع", "المدفوع", "المتبقي",
                         "هامش الربح"], height=44)
    pays = ["نقدي", "آجل", "تحويل"]
    for k in range(1, 61):
        r = L0 + k - 1
        demo = k <= DEMO_ROWS
        inv = 7000 + k if demo else None
        day = (k * 3) % 27 + 1
        date = dt.date(2026, 12, day) if demo else None
        cust = CUSTOMERS[(k * 5) % len(CUSTOMERS)][0] if demo else None
        item = ITEMS[(k * 7) % len(ITEMS)][0] if demo else None
        qty = (k * 3) % 8 + 1 if demo else None
        disc = (k % 5) * 50 if demo else None
        pay = pays[k % 3] if demo else None
        style(ws.cell(row=r, column=1), inv, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2), date, bg=INPUT, align="center", locked=False,
              fmt=FMT_DATE)
        style(ws.cell(row=r, column=3), cust, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=4),
              '=IF($C%d="","",VLOOKUP($C%d,%s:%s,2,0))' % (r, r, crng("A"), crng("B")),
              bg=CALC, align="right")
        style(ws.cell(row=r, column=5), item, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=6),
              '=IF($E%d="","",VLOOKUP($E%d,%s:%s,2,0))' % (r, r, irng("A"), irng("B")),
              bg=CALC, align="right")
        style(ws.cell(row=r, column=7),
              '=IF($E%d="","",VLOOKUP($E%d,%s:%s,4,0))' % (r, r, irng("A"), irng("D")),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=8), qty, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=9),
              '=IF(OR($G%d="",$H%d=""),"",ROUND($G%d*$H%d,2))' % (r, r, r, r),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=10), disc, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
        style(ws.cell(row=r, column=11),
              '=IF($I%d="","",MAX(0,$I%d-IF($J%d="",0,$J%d)))' % (r, r, r, r),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=12),
              '=IF($K%d="","",ROUND($K%d*%s,2))' % (r, r, VAT),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=13),
              '=IF($K%d="","",$K%d+$L%d)' % (r, r, r),
              bg=CALC, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=14), pay, bg=INPUT, align="center", locked=False)
        if demo:
            total = None  # يُحسب بالمعادلة؛ المدفوع التجريبي: كامل إلا للآجل
            paid = 0 if pay == "آجل" else -1  # -1 إشارة: يُملأ بمعادلة
        style(ws.cell(row=r, column=15),
              ('=IF($M%d="","",IF($N%d="آجل",0,$M%d))' % (r, r, r)) if demo else None,
              bg=INPUT, align="center", locked=False, fmt=FMT_MONEY)
        style(ws.cell(row=r, column=16),
              '=IF($M%d="","",MAX(0,$M%d-IF($O%d="",0,$O%d)))' % (r, r, r, r),
              bg=RED, align="center", fmt=FMT_MONEY)
        style(ws.cell(row=r, column=17),
              ('=IF($E%d="","",ROUND(($G%d-VLOOKUP($E%d,%s:%s,3,0))*IF($H%d="",0,$H%d)'
               '-IF($J%d="",0,$J%d),2))' % (r, r, r, irng("A"), irng("C"), r, r, r, r)),
              bg=GREEN, align="center", fmt=FMT_MONEY)
    formula_dv(ws, "%s!$A$%d:$A$%d" % (BASE, CD0, CD1),
               "C%d:C%d" % (L0, L1))
    formula_dv(ws, "%s!$A$%d:$A$%d" % (BASE, I0, I1), "E%d:E%d" % (L0, L1))
    list_dv(ws, pays, "N%d:N%d" % (L0, L1), title="طريقة الدفع")
    num_dv(ws, "H%d:H%d" % (L0, L1), lo=1, hi=10000, decimal=False)
    num_dv(ws, "J%d:J%d" % (L0, L1), lo=0, hi=1000000)
    ws.freeze_panes = "A6"
    print_setup(ws, title_rows="1:5", fit_w=2)
    protect(ws)


def build_stmt(ws):
    widths(ws, {"A": 12, "B": 13, "C": 14, "D": 24, "E": 11, "F": 14, "G": 14,
                "H": 14, "I": 13})
    section(ws, 4, "كشف حساب عميل - اختر كود العميل من القائمة المنسدلة", 9)
    style(ws.cell(row=5, column=1), "كود العميل", bold=True, bg=LIGHT, align="center")
    style(ws.cell(row=5, column=2), 201, bold=True, bg=INPUT, align="center",
          locked=False, fmt=FMT_INT)
    formula_dv(ws, "%s!$A$%d:$A$%d" % (BASE, CD0, CD1), "B5")
    style(ws.cell(row=5, column=4), "اسم العميل", bold=True, bg=LIGHT, align="center")
    ws.merge_cells("E5:G5")
    style(ws.cell(row=5, column=5),
          '=IF($B$5="","",VLOOKUP($B$5,%s:%s,2,0))' % (crng("A"), crng("B")),
          bold=True, size=12, color=NAVY, bg=CALC, align="center")
    style(ws.cell(row=5, column=8), "الحد الائتماني", bold=True, bg=LIGHT,
          align="center")
    style(ws.cell(row=5, column=9),
          '=IF($B$5="","",VLOOKUP($B$5,%s:%s,4,0))' % (crng("A"), crng("D")),
          bg=CALC, align="center", fmt=FMT_MONEY)
    # مؤشرات العميل
    style(ws.cell(row=7, column=1), "إجمالي الفواتير", bold=True, color=WHITE,
          bg=NAVY, align="center")
    ws.merge_cells("A7:B7")
    style(ws.cell(row=8, column=1),
          '=IF($B$5="","",SUMIFS(%s,%s,$B$5))' % (lrng("M"), lrng("C")),
          bold=True, size=13, bg=CALC, align="center", fmt=FMT_MONEY)
    ws.merge_cells("A8:B8")
    style(ws.cell(row=7, column=3), "إجمالي المدفوع", bold=True, color=WHITE,
          bg=NAVY, align="center")
    ws.merge_cells("C7:D7")
    style(ws.cell(row=8, column=3),
          '=IF($B$5="","",SUMIFS(%s,%s,$B$5))' % (lrng("O"), lrng("C")),
          bold=True, size=13, bg=GREEN, align="center", fmt=FMT_MONEY)
    ws.merge_cells("C8:D8")
    style(ws.cell(row=7, column=5), "الرصيد المتبقي", bold=True, color=WHITE,
          bg=NAVY, align="center")
    ws.merge_cells("E7:F7")
    style(ws.cell(row=8, column=5),
          '=IF($B$5="","",SUMIFS(%s,%s,$B$5))' % (lrng("P"), lrng("C")),
          bold=True, size=13, bg=RED, align="center", fmt=FMT_MONEY)
    ws.merge_cells("E8:F8")
    style(ws.cell(row=7, column=7), "عدد الفواتير", bold=True, color=WHITE, bg=NAVY,
          align="center")
    ws.merge_cells("G7:H7")
    style(ws.cell(row=8, column=7),
          '=IF($B$5="","",COUNTIFS(%s,$B$5))' % (lrng("C")),
          bold=True, size=13, bg=CALC, align="center", fmt=FMT_INT)
    ws.merge_cells("G8:H8")
    ws.merge_cells("A9:I9")
    style(ws.cell(row=9, column=1),
          '=IF(N($G$8)>30,"تنبيه: للعميل "&$G$8&" فاتورة، والكشف يعرض أول 30 فاتورة فقط. الإجماليات أعلاه تشمل كل الفواتير.","")',
          bold=True, color="B71C1C", align="center")
    section(ws, 10, "حركة الفواتير (تُجلب تلقائياً من سجل المبيعات)", 9)
    table_header(ws, 11, ["م", "رقم الفاتورة", "التاريخ", "اسم الصنف", "الكمية",
                          "الإجمالي النهائي", "المدفوع", "المتبقي", "طريقة الدفع"],
                 height=34)
    # نمط المطابقة التسلسلية (كما في ملف الكنترول): العمود J مساعد مخفي يحمل
    # رقم صف ظهور العميل رقم k داخل سجل الفواتير، والبيانات تُجلب بـ INDEX.
    anchor = "'%s'!$C$%d" % (LOG, L0)
    for k in range(1, 31):
        r = 11 + k
        if k == 1:
            helper = '=IFERROR(MATCH($B$5,%s,0),"")' % lrng("C")
        else:
            helper = ('=IF($J%d="","",IFERROR(MATCH($B$5,OFFSET(%s,$J%d,0,%d-$J%d,1),0)+$J%d,""))'
                      % (r - 1, anchor, r - 1, 1 + L1 - L0, r - 1, r - 1))
        style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
        src = {"B": "A", "C": "B", "D": "F", "E": "H", "F": "M", "G": "O",
               "H": "P", "I": "N"}
        for col, srccol in src.items():
            fmt = None
            if col in ("F", "G", "H"):
                fmt = FMT_MONEY
            elif col == "C":
                fmt = FMT_DATE
            elif col in ("B", "E"):
                fmt = FMT_INT
            style(ws.cell(row=r, column=ord(col) - 64),
                  '=IF($J%d="","",INDEX(%s,$J%d))' % (r, lrng(srccol), r),
                  bg=CALC, align="center" if col != "D" else "right", fmt=fmt)
        # العمود J المخفي: رقم صف k داخل السجل
        style(ws.cell(row=r, column=10), helper, size=8, color=MUTED, bg=LIGHT)
    ws.column_dimensions["J"].hidden = True
    print_setup(ws, title_rows="1:11", fit_w=1)
    protect(ws)


def build_home(ws):
    widths(ws, {"A": 24, "B": 12, "C": 14, "D": 4, "E": 12, "F": 12, "G": 12,
                "H": 12, "I": 12, "J": 12, "K": 12, "L": 12})
    section(ws, 5, "لوحة مؤشرات المبيعات", 12)
    kpi(ws, 6, 1, "إجمالي المبيعات", "=SUM(%s)" % lrng("M"), fmt=FMT_MONEY, span=3)
    kpi(ws, 6, 4, "إجمالي المحصل", "=SUM(%s)" % lrng("O"), bg=GREEN, fmt=FMT_MONEY,
        span=3)
    kpi(ws, 6, 7, "إجمالي المديونيات (الآجل)", "=SUM(%s)" % lrng("P"), bg=RED,
        fmt=FMT_MONEY, span=3)
    kpi(ws, 6, 10, "صافي الربح", "=SUM(%s)" % lrng("Q"), bg=GREEN, fmt=FMT_MONEY,
        span=3)
    clock(ws, 9, 9, span=4)
    section(ws, 9, "الكميات المباعة حسب الصنف وأكثرها مبيعاً", 7)
    table_header(ws, 10, ["الصنف", "الكمية المباعة", "قيمة المبيعات"], start_col=1,
                 height=26)
    for i in range(len(ITEMS)):
        r = 11 + i
        style(ws.cell(row=r, column=1),
              "=INDEX(%s,%d)" % (irng("B"), i + 1), bg=LIGHT, align="right", wrap=False)
        style(ws.cell(row=r, column=2),
              "=SUMIFS(%s,%s,'%s'!$A$%d)" % (lrng("H"), lrng("E"), BASE, I0 + i),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=3),
              "=SUMIFS(%s,%s,'%s'!$A$%d)" % (lrng("M"), lrng("E"), BASE, I0 + i),
              bg=CALC, align="center", fmt=FMT_MONEY)
    tr = 11 + len(ITEMS)
    style(ws.cell(row=tr, column=1), "أكثر الأصناف مبيعاً", bold=True, color=WHITE,
          bg=NAVY, align="center")
    ws.merge_cells(start_row=tr, start_column=2, end_row=tr, end_column=3)
    style(ws.cell(row=tr, column=2),
          "=INDEX($A$11:$A$%d,MATCH(MAX($B$11:$B$%d),$B$11:$B$%d,0))" % (tr - 1, tr - 1, tr - 1),
          bold=True, size=12, color=NAVY, bg=YELLOW, align="center")
    ch = BarChart()
    ch.type = "bar"
    ch.title = "الكميات المباعة حسب الصنف"
    ch.height = 6.5
    ch.width = 13
    data = Reference(ws, min_col=2, min_row=10, max_row=10 + len(ITEMS))
    cats = Reference(ws, min_col=1, min_row=11, max_row=10 + len(ITEMS))
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(cats)
    ch.legend = None
    ws.add_chart(ch, "E13")
    section(ws, 28, "الانتقال السريع بين وحدات النظام", 12)
    targets = [s for s in SHEETS if s != HOME]
    for i, name in enumerate(targets):
        r = 29 + i // 3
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


def build_sales_wb(path):
    wb = new_wb()
    ws_home = add_sheet(wb, HOME)
    ws_base = add_sheet(wb, BASE)
    ws_log = add_sheet(wb, LOG)
    ws_stmt = add_sheet(wb, STMT)
    build_base(ws_base)
    build_log(ws_log)
    build_stmt(ws_stmt)
    build_home(ws_home)
    nav_links = [(NAV_LABEL[s], s) for s in SHEETS if s != HOME]
    for ws in wb.worksheets:
        if ws.title == HOME:
            continue
        header(ws, ws.title.replace("_", " "), "نظام إدارة المبيعات", 12)
        nav(ws, 3, [(NAV_LABEL[HOME], HOME)] + nav_links, 12)
    header(ws_home, "نظام إدارة المبيعات", "متابعة المبيعات والعملاء والتحصيل", 12)
    nav(ws_home, 3, nav_links, 12)
    wb.save(path)
    return path
