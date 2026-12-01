# -*- coding: utf-8 -*-
"""الملف الخامس: نظام إدارة المخازن."""
import datetime as dt
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from common import (new_wb, add_sheet, style, header, nav, section, table_header,
                    widths, kpi, clock, list_dv, num_dv, formula_dv, protect,
                    print_setup, green_if, red_if, equals_rule, NAVY, NAVY_2,
                    LIGHT, INPUT, CALC, GREEN, RED, YELLOW, WHITE, DARK, MUTED,
                    FMT_MONEY, FMT_INT, FMT_PCT, FMT_DATE, FMT_DATETIME)

HOME = "الرئيسية"
CARD = "بطاقة_الأصناف_والأرصدة"
IN = "حركة_الوارد_إضافة"
OUT = "حركة_المنصرف_صرف"
SHEETS = [HOME, CARD, IN, OUT]
NAV_LABEL = {HOME: "الرئيسية", CARD: "الأصناف", IN: "الوارد", OUT: "المنصرف"}

ITEMS = [
    (1001, "طابعة ليزر مكتبية", "قطعة", 3, 8, 3200),
    (1002, "ورق تصوير A4 (كرتونة)", "كرتونة", 10, 40, 850),
    (1003, "حبر طابعة أصلي", "عبوة", 8, 25, 450),
    (1004, "جهاز لابتوب اقتصادي", "قطعة", 2, 6, 14500),
    (1005, "شاشة كمبيوتر 24 بوصة", "قطعة", 3, 10, 3800),
    (1006, "لوحة مفاتيح وماوس", "طقم", 5, 20, 320),
    (1007, "كرسي مكتب دوار", "قطعة", 2, 7, 1900),
    (1008, "مكتب خشبي 120 سم", "قطعة", 2, 5, 2600),
    (1009, "دولاب حفظ ملفات", "قطعة", 1, 4, 3100),
    (1010, "آلة حاسبة مكتبية", "قطعة", 4, 15, 180),
    (1011, "دفاتر محاسبة (طقم)", "طقم", 6, 30, 240),
    (1012, "أقلام ومستلزمات (طقم)", "طقم", 10, 50, 150),
]
I0, I1 = 6, 6 + len(ITEMS) - 1
IN0, IN1 = 6, 6 + 40 - 1     # 40 صفاً للوارد (25 تجريبية)
OUT0, OUT1 = 6, 6 + 40 - 1   # 40 صفاً للمنصرف (25 تجريبية)
DEMO = 25


def irng(col):
    return "'%s'!$%s$%d:$%s$%d" % (CARD, col, I0, col, I1)


def inrng(col):
    return "'%s'!$%s$%d:$%s$%d" % (IN, col, IN0, col, IN1)


def outrng(col):
    return "'%s'!$%s$%d:$%s$%d" % (OUT, col, OUT0, col, OUT1)


def build_card(ws):
    widths(ws, {"A": 10, "B": 28, "C": 10, "D": 12, "E": 13, "F": 13, "G": 13,
                "H": 14, "I": 22, "J": 14, "K": 14})
    section(ws, 4, "بطاقة الأصناف والأرصدة - الوارد والمنصرف والرصيد الحالي تُحسب تلقائياً من حركتي المخزن", 11)
    table_header(ws, 5, ["كود الصنف", "اسم الصنف", "الوحدة", "حد الطلب (الأدنى)",
                         "رصيد أول المدة", "إجمالي الوارد", "إجمالي المنصرف",
                         "الرصيد الحالي الفعلي", "حالة المخزون", "سعر التكلفة",
                         "قيمة الرصيد الحالي"], height=44)
    for i, (code, name, unit, limit, opening, cost) in enumerate(ITEMS):
        r = I0 + i
        style(ws.cell(row=r, column=1), code, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=2), name, bg=INPUT, locked=False)
        style(ws.cell(row=r, column=3), unit, bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=4), limit, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=5), opening, bg=INPUT, align="center",
              locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=6),
              "=SUMIFS(%s,%s,$A%d)" % (inrng("F"), inrng("D"), r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=7),
              "=SUMIFS(%s,%s,$A%d)" % (outrng("F"), outrng("D"), r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=8), "=E%d+F%d-G%d" % (r, r, r), bold=True,
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=9),
              '=IF(H%d<=D%d,"اطلب الآن - وصل للحد الأدنى","متوفر")' % (r, r),
              bg=CALC, align="center")
        style(ws.cell(row=r, column=10), cost, bg=INPUT, align="center",
              locked=False, fmt=FMT_MONEY)
        style(ws.cell(row=r, column=11), "=H%d*J%d" % (r, r), bg=GREEN,
              align="center", fmt=FMT_MONEY)
    green_if(ws, "I%d:I%d" % (I0, I1), '$I%d="متوفر"' % I0)
    red_if(ws, "I%d:I%d" % (I0, I1), '$I%d<>"متوفر"' % I0)
    red_if(ws, "H%d:H%d" % (I0, I1), '$H%d<=$D%d' % (I0, I0))
    num_dv(ws, "D%d:E%d" % (I0, I1), lo=0, hi=100000, decimal=False)
    num_dv(ws, "J%d:J%d" % (I0, I1), lo=0, hi=10000000)
    ws.freeze_panes = "A6"
    print_setup(ws, title_rows="1:5", fit_w=1)
    protect(ws)


def build_in(ws):
    widths(ws, {"A": 11, "B": 12, "C": 24, "D": 11, "E": 26, "F": 13, "G": 13})
    section(ws, 4, "حركة الوارد - أذون إضافة المخزن (إدخال يدوي، واسم الصنف يُجلب تلقائياً)", 7)
    table_header(ws, 5, ["رقم الإذن", "التاريخ", "المورد", "كود الصنف", "اسم الصنف",
                         "الكمية الواردة", "سعر الشراء"], height=36)
    suppliers = ["شركة التوريدات المتحدة", "مؤسسة النور للاستيراد",
                 "شركة المكتب الحديث", "مصنع الجودة"]
    today = dt.date.today()
    for k in range(1, 41):
        r = IN0 + k - 1
        demo = k <= DEMO
        day = (k * 4) % 27 + 1
        # آخر إذنين تجريبيين بتاريخ اليوم حتى تظهر حركة اليوم في الرئيسية
        date = today if k in (DEMO - 1, DEMO) else (dt.date(2026, 12, day) if demo else None)
        item = ITEMS[(k * 3) % len(ITEMS)][0] if demo else None
        qty = (k * 2) % 10 + 2 if demo else None
        price = ITEMS[(k * 3) % len(ITEMS)][5] if demo else None
        style(ws.cell(row=r, column=1), 5000 + k if demo else None, bg=INPUT,
              align="center", locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=2), date, bg=INPUT, align="center", locked=False,
              fmt=FMT_DATE)
        style(ws.cell(row=r, column=3), suppliers[k % 4] if demo else None, bg=INPUT,
              locked=False)
        style(ws.cell(row=r, column=4), item, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=5),
              '=IF($D%d="","",VLOOKUP($D%d,%s:%s,2,0))' % (r, r, irng("A"), irng("B")),
              bg=CALC, align="right")
        style(ws.cell(row=r, column=6), qty, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=7), price, bg=INPUT, align="center", locked=False,
              fmt=FMT_MONEY)
    formula_dv(ws, "%s!$A$%d:$A$%d" % (CARD, I0, I1), "D%d:D%d" % (IN0, IN1))
    num_dv(ws, "F%d:F%d" % (IN0, IN1), lo=1, hi=100000, decimal=False)
    ws.freeze_panes = "A6"
    print_setup(ws, title_rows="1:5", fit_w=1)
    protect(ws)


def build_out(ws):
    widths(ws, {"A": 11, "B": 12, "C": 24, "D": 11, "E": 26, "F": 13, "G": 14,
                "H": 22})
    section(ws, 4, "حركة المنصرف - أذون صرف المخزن (تنبيه أحمر إذا تجاوزت الكمية الرصيد المتاح)", 8)
    table_header(ws, 5, ["رقم الإذن", "التاريخ", "الجهة المستلمة", "كود الصنف",
                         "اسم الصنف", "الكمية المنصرفة", "الرصيد المتاح",
                         "حالة الصرف"], height=36)
    dests = ["قسم الإدارة", "قسم الحسابات", "قسم المبيعات", "فرع الإسماعيلية",
             "فرع القاهرة"]
    today = dt.date.today()
    for k in range(1, 41):
        r = OUT0 + k - 1
        demo = k <= DEMO
        day = (k * 5) % 27 + 1
        date = today if k == DEMO else (dt.date(2026, 12, day) if demo else None)
        item = ITEMS[(k * 7) % len(ITEMS)][0] if demo else None
        qty = (k * 3) % 3 + 1 if demo else None
        style(ws.cell(row=r, column=1), 6000 + k if demo else None, bg=INPUT,
              align="center", locked=False, fmt=FMT_INT)
        style(ws.cell(row=r, column=2), date, bg=INPUT, align="center", locked=False,
              fmt=FMT_DATE)
        style(ws.cell(row=r, column=3), dests[k % 5] if demo else None, bg=INPUT,
              locked=False)
        style(ws.cell(row=r, column=4), item, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=5),
              '=IF($D%d="","",VLOOKUP($D%d,%s:%s,2,0))' % (r, r, irng("A"), irng("B")),
              bg=CALC, align="right")
        style(ws.cell(row=r, column=6), qty, bg=INPUT, align="center", locked=False,
              fmt=FMT_INT)
        style(ws.cell(row=r, column=7),
              '=IF($D%d="","",VLOOKUP($D%d,%s:%s,8,0))' % (r, r, irng("A"), irng("H")),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=8),
              '=IF($F%d="","",IF($F%d>$G%d,"تحذير: يتجاوز الرصيد المتاح","سليم"))'
              % (r, r, r), bg=CALC, align="center")
    formula_dv(ws, "%s!$A$%d:$A$%d" % (CARD, I0, I1), "D%d:D%d" % (OUT0, OUT1))
    num_dv(ws, "F%d:F%d" % (OUT0, OUT1), lo=1, hi=100000, decimal=False)
    red_if(ws, "F%d:F%d" % (OUT0, OUT1), 'AND($F%d<>"",$F%d>$G%d)' % (OUT0, OUT0, OUT0))
    red_if(ws, "H%d:H%d" % (OUT0, OUT1), 'AND($H%d<>"",$H%d<>"سليم")' % (OUT0, OUT0))
    green_if(ws, "H%d:H%d" % (OUT0, OUT1), '$H%d="سليم"' % OUT0)
    ws.freeze_panes = "A6"
    print_setup(ws, title_rows="1:5", fit_w=1)
    protect(ws)


def build_home(ws):
    widths(ws, {"A": 24, "B": 12, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12,
                "H": 12, "I": 12, "J": 12, "K": 12, "L": 12})
    section(ws, 5, "لوحة مؤشرات المخزن", 12)
    kpi(ws, 6, 1, "إجمالي قيمة المخزون الحالي (بسعر التكلفة)", "=SUM(%s)" % irng("K"),
        fmt=FMT_MONEY, span=3)
    kpi(ws, 6, 4, "أصناف وصلت لحد إعادة الطلب (نواقص)",
        '=COUNTIF(%s,"اطلب الآن*")' % irng("I"), bg=RED, fmt=FMT_INT, span=3)
    kpi(ws, 6, 7, "وارد اليوم (كمية)",
        "=SUMIFS(%s,%s,TODAY())" % (inrng("F"), inrng("B")), bg=GREEN, fmt=FMT_INT,
        span=3)
    kpi(ws, 6, 10, "منصرف اليوم (كمية)",
        "=SUMIFS(%s,%s,TODAY())" % (outrng("F"), outrng("B")), bg=CALC, fmt=FMT_INT,
        span=3)
    clock(ws, 9, 9, span=4)
    section(ws, 9, "الأصناف التي تحتاج إعادة طلب الآن", 7)
    table_header(ws, 10, ["الصنف", "الرصيد الحالي", "حد الطلب"], start_col=1,
                 height=26)
    # قائمة ثابتة بحالة كل صنف مع تنسيق شرطي أحمر على من وصل للحد
    for i in range(len(ITEMS)):
        r = 11 + i
        style(ws.cell(row=r, column=1), "=INDEX(%s,%d)" % (irng("B"), i + 1),
              bg=LIGHT, align="right", wrap=False)
        style(ws.cell(row=r, column=2), "=INDEX(%s,%d)" % (irng("H"), i + 1),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=3), "=INDEX(%s,%d)" % (irng("D"), i + 1),
              bg=CALC, align="center", fmt=FMT_INT)
    red_if(ws, "A11:C%d" % (10 + len(ITEMS)), '$B11<=$C11')
    section(ws, 13 + len(ITEMS), "الانتقال السريع بين وحدات النظام", 12)
    targets = [s for s in SHEETS if s != HOME]
    for i, name in enumerate(targets):
        r = 14 + len(ITEMS) + i // 3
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


def build_inventory_wb(path):
    wb = new_wb()
    ws_home = add_sheet(wb, HOME)
    ws_card = add_sheet(wb, CARD)
    ws_in = add_sheet(wb, IN)
    ws_out = add_sheet(wb, OUT)
    build_card(ws_card)
    build_in(ws_in)
    build_out(ws_out)
    build_home(ws_home)
    nav_links = [(NAV_LABEL[s], s) for s in SHEETS if s != HOME]
    for ws in wb.worksheets:
        if ws.title == HOME:
            continue
        header(ws, ws.title.replace("_", " "), "نظام إدارة المخازن", 12)
        nav(ws, 3, [(NAV_LABEL[HOME], HOME)] + nav_links, 12)
    header(ws_home, "نظام إدارة المخازن", "مراقبة المخزون وحركة الوارد والمنصرف", 12)
    nav(ws_home, 3, nav_links, 12)
    wb.save(path)
    return path
