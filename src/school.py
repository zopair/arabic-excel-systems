# -*- coding: utf-8 -*-
"""الملف الأول: نظام الكنترول المدرسي الشامل."""
import random
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import PatternFill, Font
from openpyxl.formatting.rule import CellIsRule, DataBarRule
from common import *

ADM = "البيانات_الإدارية"
BASE = "قاعدة_البيانات_والرصد"
HOME = "الرئيسية"
SUBJECTS = ["عربي", "إنجليزي", "رياضيات", "علوم", "دراسات", "نشاط 1", "نشاط 2", "دين"]
GRADES = ["الأول", "الثاني", "الثالث"]
R0, N_DATA = 5, 200
R1 = R0 + N_DATA - 1

NAV_LABEL = {HOME: "الرئيسية", ADM: "الإدارية", BASE: "القاعدة",
             "ترحيل_الدور_الثاني": "الدور الثاني", "النتيجة_بالدرجة_والتقدير": "الدرجة",
             "النتيجة_بالدرجات_والترتيب": "الترتيب", "الأوائل": "الأوائل",
             "أرقام_الجلوس_والمناداة": "الجلوس", "بيان_النجاح": "البيان",
             "الشيت_الورقي_وأعمال_السنة": "الشيت", "إحصاء_النتيجة": "الإحصاء",
             "دليل_النسخ_والحذف": "الدليل"}
SHEETS = [HOME, ADM, BASE, "ترحيل_الدور_الثاني", "النتيجة_بالدرجة_والتقدير",
          "النتيجة_بالدرجات_والترتيب", "الأوائل", "أرقام_الجلوس_والمناداة",
          "بيان_النجاح", "الشيت_الورقي_وأعمال_السنة", "إحصاء_النتيجة",
          "دليل_النسخ_والحذف"]


def q(name):
    return "'%s'" % name


def rng(sheet, col, row0=R0, row1=R1):
    return "%s!$%s$%d:$%s$%d" % (q(sheet), col, row0, col, row1)


def adm_row(i):
    return 14 + i


def work_col(i):
    return L(8 + 2 * i)


def exam_col(i):
    return L(9 + 2 * i)


def demo_students():
    rnd = random.Random(2026)
    first = ["أحمد", "محمد", "مصطفى", "يوسف", "كريم", "عمر", "زياد", "حسن", "إبراهيم", "خالد",
             "مريم", "فاطمة", "سلمى", "نور", "هبة", "أمنية", "رنا", "ملك", "جنى", "سارة"]
    family = ["عبد الرحمن", "السيد", "حسين", "الشريف", "فؤاد", "رمضان", "عبد الله", "مصطفى",
              "النجار", "عبد العزيز", "سالم", "الطحاوي"]
    rows, code = [], 1001
    for gi, g in enumerate(GRADES):
        for n in range(12):
            female = n >= 6
            name = "%s %s %s %s" % (
                rnd.choice(first[10:] if female else first[:10]),
                rnd.choice(family), rnd.choice(family), rnd.choice(family))
            rows.append([code, name, "بنات" if female else "بنين",
                         "مسلم" if rnd.random() > 0.15 else "مسيحي", g,
                         rnd.choice(["أ", "ب", "ج"]), "مقيد"])
            code += 1
    return rows


def build_school(path):
    wb = new_wb()
    ws_home = add_sheet(wb, HOME)
    ws_adm = add_sheet(wb, ADM)
    ws_base = add_sheet(wb, BASE)
    ws_tr = add_sheet(wb, "ترحيل_الدور_الثاني")
    ws_deg = add_sheet(wb, "النتيجة_بالدرجة_والتقدير")
    ws_rank = add_sheet(wb, "النتيجة_بالدرجات_والترتيب")
    ws_top = add_sheet(wb, "الأوائل")
    ws_seat = add_sheet(wb, "أرقام_الجلوس_والمناداة")
    ws_cert = add_sheet(wb, "بيان_النجاح")
    ws_blank = add_sheet(wb, "الشيت_الورقي_وأعمال_السنة")
    ws_stat = add_sheet(wb, "إحصاء_النتيجة")
    ws_guide = add_sheet(wb, "دليل_النسخ_والحذف")

    build_adm(ws_adm)
    build_base(ws_base)
    build_transfer(ws_tr, ws_base)
    build_degree(ws_deg)
    build_rank(ws_rank)
    build_top(ws_top)
    build_seat(ws_seat)
    build_cert(ws_cert, ws_adm)
    build_blank(ws_blank)
    build_stat(ws_stat)
    build_guide(ws_guide)
    build_home(ws_home)

    nav_links = [(NAV_LABEL[s], s) for s in SHEETS if s != HOME]
    for ws in wb.worksheets:
        if ws.title == HOME:
            continue
        header(ws, ws.title.replace("_", " "), "نظام الكنترول المدرسي الشامل", 12)
        nav(ws, 3, [(NAV_LABEL[HOME], HOME)] + nav_links, 12)
    wb.save(path)
    return path


def q(name):
    return name


def build_adm(ws):
    widths(ws, {"A": 26, "B": 22, "C": 22, "D": 22, "E": 22, "F": 4})
    section(ws, 5, "بيانات المدرسة والكنترول", 5)
    labels = [("الإدارة", "إدارة شرق الإسماعيلية التعليمية"),
              ("المدرسة", "مدرسة النور الثانوية المشتركة"),
              ("العام الدراسي", "2026 / 2027"),
              ("الفصل الدراسي", "الأول"),
              ("مدير المدرسة", "أ. محمد عبد الرحمن"),
              ("رئيس الكنترول", "أ. سامي إبراهيم")]
    for i, (lab, val) in enumerate(labels):
        r = 6 + i
        style(ws.cell(row=r, column=1), lab, bold=True, bg=LIGHT, align="right")
        style(ws.cell(row=r, column=2), val, bg=INPUT, align="right", locked=False)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    list_dv(ws, ["الأول", "الثاني"], "B9")
    section(ws, 12, "الدرجات العظمى والصغرى لكل مادة", 5)
    table_header(ws, 13, ["المادة", "الدرجة العظمى لأعمال السنة",
                          "الدرجة العظمى للتحريري", "الدرجة النهائية للمادة",
                          "الدرجة الصغرى للنجاح"])
    for i, sub in enumerate(SUBJECTS):
        r = adm_row(i)
        style(ws.cell(row=r, column=1), sub, bold=True, bg=LIGHT, align="center")
        style(ws.cell(row=r, column=2), 40, bg=INPUT, align="center", fmt=FMT_INT, locked=False)
        style(ws.cell(row=r, column=3), 60, bg=INPUT, align="center", fmt=FMT_INT, locked=False)
        style(ws.cell(row=r, column=4), "=B%d+C%d" % (r, r), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=5), 50, bg=INPUT, align="center", fmt=FMT_INT, locked=False)
    ws.merge_cells("A23:C23")
    style(ws.cell(row=23, column=1), "إجمالي الدرجات العظمى للصف", bold=True, bg=NAVY,
          color=WHITE, align="center")
    style(ws.cell(row=23, column=4), "=SUM(D%d:D%d)" % (adm_row(0), adm_row(7)), bold=True,
          bg=CALC, align="center", fmt=FMT_INT)
    style(ws.cell(row=23, column=5), None, bg=LIGHT)
    num_dv(ws, "B14:C21", 0, 200)
    num_dv(ws, "E14:E21", 0, 200)
    ws.freeze_panes = "A5"
    print_setup(ws, landscape=False)
    protect(ws)


def build_base(ws):
    cols = {"A": 12, "B": 30, "C": 9, "D": 10, "E": 9, "F": 7, "G": 10}
    for i in range(8):
        cols[work_col(i)] = 11
        cols[exam_col(i)] = 11
    cols.update({"X": 12, "Y": 11, "Z": 12, "AA": 13, "AB": 24, "AC": 11, "AD": 12,
                 "AE": 12, "AF": 12, "AG": 12, "AH": 12, "AI": 12})
    widths(ws, cols)
    heads = ["كود الطالب", "الاسم رباعي", "النوع", "الديانة", "الصف", "الفصل", "الحالة"]
    for i, sub in enumerate(SUBJECTS):
        heads += ["%s - أعمال السنة" % sub, "%s - التحريري" % sub]
    heads += ["المجموع الكلي", "النسبة المئوية", "التقدير", "حالة الطالب", "مواد الرسوب",
              "عدد مواد الرسوب", "الترتيب العام", "رقم الجلوس", "تسلسل الدور الثاني",
              "تسلسل الصف", "تسلسل عام", "مفتاح الأوائل"]
    table_header(ws, 4, heads, height=52)

    demo = demo_students()
    for r in range(R0, R1 + 1):
        d = demo[r - R0] if r - R0 < len(demo) else None
        for c in range(1, 8):
            val = d[c - 1] if d else None
            style(ws.cell(row=r, column=c), val, bg=INPUT, align="center" if c != 2 else "right",
                  locked=False)
        for i in range(8):
            for col in (work_col(i), exam_col(i)):
                style(ws.cell(row=r, column=ws[col + "4"].column), None, bg=INPUT,
                      align="center", fmt=FMT_SCORE, locked=False)
        # بيانات تجريبية للدرجات
        if d:
            for i in range(8):
                wmax = 40
                emax = 60
                base_score = random.Random(r * 31 + i).random()
                w = round(wmax * (0.6 + 0.4 * base_score))
                e = round(emax * (0.6 + 0.4 * base_score))
                ws["%s%d" % (work_col(i), r)] = w
                ws["%s%d" % (exam_col(i), r)] = e
            rowidx = r - R0
            if rowidx % 12 == 3:
                for i in (6, 7):
                    ws["%s%d" % (work_col(i), r)] = 8
                    ws["%s%d" % (exam_col(i), r)] = 12
            elif rowidx % 12 == 7:
                for i in (2, 4, 6):
                    ws["%s%d" % (work_col(i), r)] = 8
                    ws["%s%d" % (exam_col(i), r)] = 12
        style(ws.cell(row=r, column=24), '=IF($A%d="","",SUM(H%d:W%d))' % (r, r, r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=25), '=IF($A%d="","",IFERROR(X%d/%s!$D$23,0))' % (r, r, ADM),
              bg=CALC, align="center", fmt=FMT_PCT)
        style(ws.cell(row=r, column=26),
              '=IF($A%d="","",IF(Y%d>=0.85,"ممتاز",IF(Y%d>=0.75,"جيد جداً",'
              'IF(Y%d>=0.65,"جيد",IF(Y%d>=0.5,"مقبول","دون المستوى")))))'
              % (r, r, r, r, r), bg=CALC, align="center")
        cond = "+".join("(%s%d+%s%d<%s!$E$%d)*1" % (work_col(i), r, exam_col(i), r, ADM, adm_row(i))
                        for i in range(8))
        style(ws.cell(row=r, column=29), '=IF($A%d="","",%s)' % (r, cond), bg=CALC,
              align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=27),
              '=IF($A%d="","",IF(AC%d=0,"ناجح",IF(AC%d<=2,"دور ثانٍ","باقٍ للإعادة")))'
              % (r, r, r), bg=CALC, align="center")
        failed = '&'.join('IF(%s%d+%s%d<%s!$E$%d,"%s ","")'
                          % (work_col(i), r, exam_col(i), r, ADM, adm_row(i), SUBJECTS[i])
                          for i in range(8))
        style(ws.cell(row=r, column=28), '=IF($A%d="","",TRIM(%s))' % (r, failed), bg=CALC,
              align="right")
        style(ws.cell(row=r, column=30),
              '=IF($A%d="","",COUNTIFS($X$5:$X$%d,">"&X%d)'
              '+COUNTIFS($X$5:$X$%d,X%d,$AE$5:$AE$%d,"<"&AE%d)+1)'
              % (r, R1, r, R1, r, R1, r), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=31),
              '=IF($A%d="","",MATCH($E%d,{"الأول","الثاني","الثالث"},0)*1000'
              '+COUNTIFS($E$5:$E%d,$E%d))' % (r, r, r, r), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=32),
              '=IF($AA%d="دور ثانٍ",COUNTIFS($AA$5:$AA%d,"دور ثانٍ"),"")' % (r, r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=33),
              '=IF($A%d="","",COUNTIFS($E$5:$E%d,$E%d))' % (r, r, r), bg=CALC,
              align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=34),
              '=IF($A%d="","",COUNTIFS($A$5:$A%d,"<>"))' % (r, r), bg=CALC, align="center",
              fmt=FMT_INT)
        style(ws.cell(row=r, column=35),
              '=IF($A%d="","",MATCH($E%d,{"الأول","الثاني","الثالث"},0)*1000'
              '+COUNTIFS($E$5:$E$%d,$E%d,$X$5:$X$%d,">"&$X%d)'
              '+COUNTIFS($E$5:$E$%d,$E%d,$X$5:$X$%d,$X%d,$AE$5:$AE$%d,"<"&$AE%d)+1)'
              % (r, r, R1, r, R1, r, R1, r, R1, r, R1, r), bg=CALC, align="center", fmt=FMT_INT)

    list_dv(ws, ["بنين", "بنات"], "C%d:C%d" % (R0, R1))
    list_dv(ws, ["مسلم", "مسيحي"], "D%d:D%d" % (R0, R1))
    list_dv(ws, GRADES, "E%d:E%d" % (R0, R1))
    list_dv(ws, ["أ", "ب", "ج"], "F%d:F%d" % (R0, R1))
    list_dv(ws, ["مقيد", "غائب", "منسحب", "مؤجل"], "G%d:G%d" % (R0, R1))
    for i in range(8):
        num_dv(ws, "%s%d:%s%d" % (work_col(i), R0, work_col(i), R1), 0, 40)
        num_dv(ws, "%s%d:%s%d" % (exam_col(i), R0, exam_col(i), R1), 0, 60)
    equals_rule(ws, "Z%d:Z%d" % (R0, R1), "ممتاز", GREEN, "1B5E20")
    equals_rule(ws, "Z%d:Z%d" % (R0, R1), "جيد جداً", "E3F2FD", "0D47A1")
    equals_rule(ws, "Z%d:Z%d" % (R0, R1), "دون المستوى", RED, "B71C1C")
    equals_rule(ws, "AA%d:AA%d" % (R0, R1), "ناجح", GREEN, "1B5E20")
    equals_rule(ws, "AA%d:AA%d" % (R0, R1), "دور ثانٍ", YELLOW, "8D6E00")
    equals_rule(ws, "AA%d:AA%d" % (R0, R1), "باقٍ للإعادة", RED, "B71C1C")
    red_if(ws, "AB%d:AB%d" % (R0, R1), 'AND($AB%d<>"",$A%d<>"")' % (R0, R0))
    data_bar(ws, "Y%d:Y%d" % (R0, R1))
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = "A4:AI%d" % R1
    for c in ("AD", "AF", "AG", "AH", "AI"):
        ws.column_dimensions[c].hidden = True
    ws.print_area = "A1:AI45"
    print_setup(ws, title_rows="1:4", fit_w=2, area="A1:AI45")
    protect(ws)


def build_transfer(ws, ws_base):
    widths(ws, {"A": 6, "B": 12, "C": 28, "D": 9, "E": 22})
    for i in range(8):
        ws.column_dimensions[L(6 + i)].width = 12
    ws.column_dimensions["N"].width = 16
    ws.column_dimensions["O"].width = 8
    section(ws, 4, "طلاب الدور الثاني - تُجلب أسماؤهم تلقائياً من قاعدة البيانات", 14)
    heads = ["م", "كود الطالب", "الاسم رباعي", "الصف", "مواد الرسوب"] + \
            ["درجة %s" % s for s in SUBJECTS] + ["النتيجة النهائية", "مصدر"]
    table_header(ws, 5, heads, height=44)
    style(ws.cell(row=5, column=15), "مصدر", size=8, color=MUTED)
    for k in range(1, 51):
        r = 5 + k
        style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
        o = "$O%d" % r
        style(ws.cell(row=r, column=15),
              '=IFERROR(MATCH($A%d,%s,0),"")' % (r, rng(BASE, "AF")), size=8,
              color=MUTED, bg=LIGHT, align="center")
        for col, src in ((2, "A"), (3, "B"), (4, "E"), (5, "AB")):
            style(ws.cell(row=r, column=col),
                  '=IF(%s="","",INDEX(%s,%s))' % (o, rng(BASE, src), o), bg=CALC,
                  align="center" if col != 3 and col != 5 else "right")
        for i in range(8):
            style(ws.cell(row=r, column=6 + i), None, bg=INPUT, align="center",
                  fmt=FMT_SCORE, locked=False)
        terms = []
        for i in range(8):
            terms.append("((INDEX(%s,%s)+INDEX(%s,%s))<%s!$E$%d)*(%s%d<%s!$E$%d)"
                         % (rng(BASE, work_col(i)), o, rng(BASE, exam_col(i)), o, ADM,
                            adm_row(i), L(6 + i), r, ADM, adm_row(i)))
        style(ws.cell(row=r, column=14),
              '=IF(%s="","",IF(SUM(%s)=0,"ناجح دور ثانٍ","باقٍ للإعادة"))' % (o, ",".join(terms)),
              bg=CALC, align="center")
    for i in range(8):
        num_dv(ws, "%s6:%s55" % (L(6 + i), L(6 + i)), 0, 60)
    equals_rule(ws, "N6:N55", "ناجح دور ثانٍ", GREEN, "1B5E20")
    equals_rule(ws, "N6:N55", "باقٍ للإعادة", RED, "B71C1C")
    ws.column_dimensions["O"].hidden = True
    ws.freeze_panes = "C6"
    print_setup(ws, title_rows="1:5")
    protect(ws)


def _grade_filter(sel="$B$5"):
    return "((%s=%s)+(%s=\"الكل\"))" % (rng(BASE, "E"), sel, sel)


def build_degree(ws):
    widths(ws, {"A": 6, "B": 12, "C": 30, "D": 9})
    for i in range(8):
        ws.column_dimensions[L(5 + i)].width = 11
    for col, w in (("M", 12), ("N", 11), ("O", 12), ("P", 13), ("Q", 8)):
        ws.column_dimensions[col].width = w
    section(ws, 4, "كشف النتيجة بالدرجة والتقدير - اختر الصف أو اترك (الكل)", 12)
    style(ws.cell(row=5, column=1), "الصف", bold=True, bg=LIGHT, align="center", wrap=False)
    style(ws.cell(row=5, column=2), "الكل", bg=INPUT, align="center", locked=False)
    list_dv(ws, ["الكل"] + GRADES, "B5")
    heads = ["م", "كود الطالب", "الاسم رباعي", "الصف"] + SUBJECTS + \
            ["المجموع", "النسبة", "التقدير", "حالة الطالب", "مصدر"]
    table_header(ws, 7, heads, height=46)
    for k in range(1, 201):
        r = 7 + k
        o = "$Q%d" % r
        style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=17),
              '=IF($B$5="الكل",IFERROR(MATCH($A%d,%s,0),""),'
              'IFERROR(MATCH(MATCH($B$5,{"الأول","الثاني","الثالث"},0)*1000+$A%d,%s,0),""))'
              % (r, rng(BASE, "AH"), r, rng(BASE, "AE")), size=8, color=MUTED,
              bg=LIGHT, align="center")
        for col, src in ((2, "A"), (3, "B"), (4, "E")):
            style(ws.cell(row=r, column=col), '=IF(%s="","",INDEX(%s,%s))' % (o, rng(BASE, src), o),
                  bg=CALC, align="center" if col != 3 else "right")
        for i in range(8):
            style(ws.cell(row=r, column=5 + i),
                  '=IF(%s="","",INDEX(%s,%s)+INDEX(%s,%s))'
                  % (o, rng(BASE, work_col(i)), o, rng(BASE, exam_col(i)), o),
                  bg=CALC, align="center", fmt=FMT_SCORE)
        style(ws.cell(row=r, column=13), '=IF(%s="","",SUM(E%d:L%d))' % (o, r, r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=14), '=IF(%s="","",M%d/%s!$D$23)' % (o, r, ADM),
              bg=CALC, align="center", fmt=FMT_PCT)
        style(ws.cell(row=r, column=15),
              '=IF(%s="","",IF(N%d>=0.85,"ممتاز",IF(N%d>=0.75,"جيد جداً",'
              'IF(N%d>=0.65,"جيد",IF(N%d>=0.5,"مقبول","دون المستوى")))))'
              % (o, r, r, r, r), bg=CALC, align="center")
        style(ws.cell(row=r, column=16), '=IF(%s="","",INDEX(%s,%s))' % (o, rng(BASE, "AA"), o),
              bg=CALC, align="center")
    equals_rule(ws, "P8:P207", "ناجح", GREEN, "1B5E20")
    equals_rule(ws, "P8:P207", "دور ثانٍ", YELLOW, "8D6E00")
    equals_rule(ws, "P8:P207", "باقٍ للإعادة", RED, "B71C1C")
    ws.column_dimensions["Q"].hidden = True
    ws.freeze_panes = "D8"
    ws.print_area = "A1:Q60"
    print_setup(ws, title_rows="1:7", area="A1:Q60")
    protect(ws)


def build_rank(ws):
    widths(ws, {"A": 6, "B": 12, "C": 30, "D": 9})
    for i in range(8):
        ws.column_dimensions[L(5 + i)].width = 11
    for col, w in (("M", 12), ("N", 11), ("O", 12), ("P", 13), ("Q", 12), ("R", 8), ("S", 8)):
        ws.column_dimensions[col].width = w
    section(ws, 4, "كشف النتيجة بالدرجات والترتيب - مرتب تنازلياً حسب المجموع", 13)
    style(ws.cell(row=5, column=1), "الصف", bold=True, bg=LIGHT, align="center", wrap=False)
    style(ws.cell(row=5, column=2), "الكل", bg=INPUT, align="center", locked=False)
    list_dv(ws, ["الكل"] + GRADES, "B5")
    heads = ["م", "كود الطالب", "الاسم رباعي", "الصف"] + SUBJECTS + \
            ["المجموع", "النسبة", "التقدير", "حالة الطالب", "الترتيب", "مصدر", "الصف"]
    table_header(ws, 7, heads, height=46)
    for k in range(1, 201):
        r = 7 + k
        q1, q2 = "$R%d" % r, "$S%d" % r
        style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=18),
              '=IF($B$5="الكل",IFERROR(MATCH($A%d,%s,0),""),'
              'IFERROR(MATCH(MATCH($B$5,{"الأول","الثاني","الثالث"},0)*1000+$A%d,%s,0),""))'
              % (r, rng(BASE, "AD"), r, rng(BASE, "AI")), size=8, color=MUTED, bg=LIGHT,
              align="center")
        style(ws.cell(row=r, column=19), "=$R%d" % r, size=8, color=MUTED, bg=LIGHT,
              align="center")
        for col, src in ((2, "A"), (3, "B"), (4, "E")):
            style(ws.cell(row=r, column=col), '=IF(%s="","",INDEX(%s,%s))' % (q2, rng(BASE, src), q2),
                  bg=CALC, align="center" if col != 3 else "right")
        for i in range(8):
            style(ws.cell(row=r, column=5 + i),
                  '=IF(%s="","",INDEX(%s,%s)+INDEX(%s,%s))'
                  % (q2, rng(BASE, work_col(i)), q2, rng(BASE, exam_col(i)), q2),
                  bg=CALC, align="center", fmt=FMT_SCORE)
        style(ws.cell(row=r, column=13), '=IF(%s="","",SUM(E%d:L%d))' % (q2, r, r),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=14), '=IF(%s="","",M%d/%s!$D$23)' % (q2, r, ADM),
              bg=CALC, align="center", fmt=FMT_PCT)
        style(ws.cell(row=r, column=15),
              '=IF(%s="","",IF(N%d>=0.85,"ممتاز",IF(N%d>=0.75,"جيد جداً",'
              'IF(N%d>=0.65,"جيد",IF(N%d>=0.5,"مقبول","دون المستوى")))))'
              % (q2, r, r, r, r), bg=CALC, align="center")
        style(ws.cell(row=r, column=16), '=IF(%s="","",INDEX(%s,%s))' % (q2, rng(BASE, "AA"), q2),
              bg=CALC, align="center")
        style(ws.cell(row=r, column=17),
              '=IF(%s="","",IF($B$5="الكل",INDEX(%s,%s),MOD(INDEX(%s,%s),1000)))'
              % (q2, rng(BASE, "AD"), q2, rng(BASE, "AI"), q2), bg=CALC, align="center",
              fmt=FMT_INT)
    ws.conditional_formatting.add("Q8:Q207",
                                  CellIsRule(operator="lessThanOrEqual", formula=["3"],
                                             fill=PatternFill("solid", start_color=GREEN,
                                                              end_color=GREEN),
                                             font=Font(name=FONT_NAME, bold=True, color="1B5E20")))
    for c in ("R", "S"):
        ws.column_dimensions[c].hidden = True
    ws.freeze_panes = "D8"
    ws.print_area = "A1:Q60"
    print_setup(ws, title_rows="1:7", area="A1:Q60")
    protect(ws)


def build_top(ws):
    widths(ws, {"A": 10, "B": 12, "C": 32, "D": 12, "E": 12, "F": 12, "G": 4})
    for b, g in enumerate(GRADES):
        s = 4 + b * 14
        section(ws, s, "أوائل الصف %s - أول 10 طلاب" % g, 5)
        style(ws.cell(row=s, column=6), g, size=9, color=MUTED, bg=LIGHT, align="center")
        table_header(ws, s + 1, ["الترتيب", "كود الطالب", "الاسم رباعي", "المجموع", "النسبة"],
                     height=30)
        for k in range(1, 11):
            r = s + 1 + k
            h1, h2 = "$F%d" % r, "$G%d" % r
            style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
            style(ws.cell(row=r, column=6),
                  '=IFERROR(MATCH(MATCH($F$%d,{"الأول","الثاني","الثالث"},0)*1000+%d,%s,0),"")'
                  % (s, k, rng(BASE, "AI")), size=8, color=MUTED, bg=LIGHT)
            style(ws.cell(row=r, column=7), "=$F%d" % r, size=8, color=MUTED, bg=LIGHT)
            style(ws.cell(row=r, column=2), '=IF(%s="","",INDEX(%s,%s))' % (h2, rng(BASE, "A"), h2),
                  bg=CALC, align="center")
            style(ws.cell(row=r, column=3), '=IF(%s="","",INDEX(%s,%s))' % (h2, rng(BASE, "B"), h2),
                  bg=CALC, align="right")
            style(ws.cell(row=r, column=4), '=IF(%s="","",INDEX(%s,%s))' % (h2, rng(BASE, "X"), h2),
                  bg=CALC, align="center", fmt=FMT_INT)
            style(ws.cell(row=r, column=5), '=IF(%s="","",INDEX(%s,%s))' % (h2, rng(BASE, "Y"), h2),
                  bg=CALC, align="center", fmt=FMT_PCT)
    for c in ("F", "G"):
        ws.column_dimensions[c].hidden = True
    print_setup(ws, landscape=False)
    protect(ws)


def build_seat(ws):
    widths(ws, {"A": 8, "B": 12, "C": 30, "D": 9, "E": 12, "F": 18, "G": 4})
    section(ws, 4, "أرقام الجلوس واللجان - تُحسب تلقائياً من قاعدة البيانات", 6)
    table_header(ws, 5, ["م", "كود الطالب", "الاسم رباعي", "الصف", "رقم الجلوس", "اللجنة"],
                 height=30)
    for k in range(1, 61):
        r = 5 + k
        o = "$G%d" % r
        style(ws.cell(row=r, column=1), k, bg=LIGHT, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=7),
              '=IFERROR(MATCH($A%d,%s,0),"")' % (r, rng(BASE, "AH")), size=8,
              color=MUTED, bg=LIGHT)
        for col, src in ((2, "A"), (3, "B"), (4, "E")):
            style(ws.cell(row=r, column=col), '=IF(%s="","",INDEX(%s,%s))' % (o, rng(BASE, src), o),
                  bg=CALC, align="center" if col != 3 else "right")
        style(ws.cell(row=r, column=5), '=IF(%s="","",INDEX(%s,%s))' % (o, rng(BASE, "AE"), o),
              bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=6),
              '=IF(%s="","","لجنة "&(INT((MOD(E%d,1000)-1)/20)+1))' % (o, r), bg=CALC,
              align="center")
    ws.column_dimensions["G"].hidden = True
    s = 68
    section(ws, s, "قالب ملصقات أرقام الجلوس (للطباعة) - اكتب الرقم يدوياً أو اربطه بالجدول", 6)
    for row_i in range(5):
        for col_i in range(3):
            r = s + 2 + row_i * 3
            c = 1 + col_i * 2
            ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 1)
            style(ws.cell(row=r, column=c), "رقم الجلوس", size=9, color=MUTED, bg=LIGHT,
                  align="center")
            ws.merge_cells(start_row=r + 1, start_column=c, end_row=r + 1, end_column=c + 1)
            style(ws.cell(row=r + 1, column=c), None, bold=True, size=20, bg=INPUT,
                  align="center", locked=False, fmt=FMT_INT)
            ws.merge_cells(start_row=r + 2, start_column=c, end_row=r + 2, end_column=c + 1)
            style(ws.cell(row=r + 2, column=c), "الصف: ..........    اللجنة: ..........",
                  size=9, color=MUTED, bg=WHITE, align="center")
    s2 = s + 18
    section(ws, s2, "خط سير اللجان (من رقم ... إلى رقم ... ومقر اللجنة)", 6)
    table_header(ws, s2 + 1, ["اللجنة", "من رقم", "إلى رقم", "عدد الطلاب", "مقر اللجنة", "ملاحظات"],
                 height=30)
    for n in range(1, 11):
        r = s2 + 1 + n
        style(ws.cell(row=r, column=1), "لجنة %d" % n, bold=True, bg=LIGHT, align="center")
        style(ws.cell(row=r, column=2), "=1001+(%d-1)*20" % n, bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=3), "=B%d+19" % r, bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=4), 20, bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=5), "دور أول - الدور الأرضي" if n <= 5 else "دور ثانٍ - الدور الأول",
              bg=INPUT, align="center", locked=False)
        style(ws.cell(row=r, column=6), None, bg=INPUT, align="center", locked=False)
    print_setup(ws, title_rows="1:5")
    protect(ws)


W20 = ('{"صفر","واحد","اثنان","ثلاثة","أربعة","خمسة","ستة","سبعة","ثمانية","تسعة",'
       '"عشرة","أحد عشر","اثنا عشر","ثلاثة عشر","أربعة عشر","خمسة عشر","ستة عشر",'
       '"سبعة عشر","ثمانية عشر","تسعة عشر"}')
TENS = '{"عشرون","ثلاثون","أربعون","خمسون","ستون","سبعون","ثمانون","تسعون"}'
HUND = ('{"","مئة","مئتان","ثلاثمئة","أربعمئة","خمسمئة","ستمئة","سبعمئة","ثمانمئة",'
        '"تسعمئة"}')


def tafqeet(ref):
    h = "INT(%s/100)" % ref
    rem = "MOD(%s,100)" % ref
    part_h = 'IF(%s=0,"",INDEX(%s,%s+1))' % (h, HUND, h)
    part_r = ('IF(%s=0,"",IF(%s<20,INDEX(%s,%s+1),INDEX(%s,INT(%s/10)-1)'
              '&IF(MOD(%s,10)>0," و"&INDEX(%s,MOD(%s,10)+1),"")))'
              % (rem, rem, W20, rem, TENS, rem, rem, W20, rem))
    return ('"فقط "&IF(INT(%s)=0,"صفر",%s&IF(AND(%s>0,%s>0)," و","")&%s)&" درجة لا غير"'
            % (ref, part_h, h, rem, part_r))


def build_cert(ws, ws_adm):
    widths(ws, {"A": 18, "B": 16, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16})
    section(ws, 4, "بيان نجاح - اختر كود الطالب من القائمة المنسدلة", 8)
    style(ws.cell(row=5, column=1), "كود الطالب", bold=True, bg=LIGHT, align="center")
    style(ws.cell(row=5, column=2), None, bg=INPUT, align="center", locked=False)
    formula_dv(ws, "%s!$A$%d:$A$%d" % (BASE, R0, R1), "B5")
    m = "MATCH($B$5,%s,0)" % rng(BASE, "A")
    ws.merge_cells("A7:H7")
    style(ws.cell(row=7, column=1), "بيان نجاح", bold=True, size=20, color=WHITE, bg=NAVY,
          align="center")
    ws.row_dimensions[7].height = 40
    ws.merge_cells("A8:H8")
    style(ws.cell(row=8, column=1),
          '=IF($B$5="","اختر كود الطالب لعرض البيان",%s!B6&"   |   "&%s!B7&"   |   "'
          '&%s!B8&"   |   الفصل الدراسي: "&%s!B9)' % (ADM, ADM, ADM, ADM),
          size=11, bg=LIGHT, align="center")
    ws.merge_cells("A9:H9")
    style(ws.cell(row=9, column=1),
          '=IF($B$5="","","الصف: "&INDEX(%s,%s)&"     |     الفصل: "&INDEX(%s,%s)'
          '&"     |     النوع: "&INDEX(%s,%s))'
          % (rng(BASE, "E"), m, rng(BASE, "F"), m, rng(BASE, "C"), m),
          size=12, bold=True, bg=INPUT, align="center")
    ws.merge_cells("A10:H10")
    style(ws.cell(row=10, column=1),
          '=IF($B$5="","","اسم الطالب: "&INDEX(%s,%s)&"     |     كود: "&$B$5)'
          % (rng(BASE, "B"), m), size=14, bold=True, bg=INPUT, align="center")
    ws.row_dimensions[10].height = 30
    table_header(ws, 12, ["المادة", "الدرجة النهائية", "الدرجة العظمى", "الدرجة الصغرى",
                          "التقدير", "", "", ""], height=30)
    ws.merge_cells("E12:H12")
    for i, sub in enumerate(SUBJECTS):
        r = 13 + i
        style(ws.cell(row=r, column=1), sub, bold=True, bg=LIGHT, align="center")
        style(ws.cell(row=r, column=2),
              '=IF($B$5="","",INDEX(%s,%s)+INDEX(%s,%s))'
              % (rng(BASE, work_col(i)), m, rng(BASE, exam_col(i)), m),
              bg=CALC, align="center", fmt=FMT_SCORE)
        style(ws.cell(row=r, column=3), "=%s!$D$%d" % (ADM, adm_row(i)), bg=CALC,
              align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=4), "=%s!$E$%d" % (ADM, adm_row(i)), bg=CALC,
              align="center", fmt=FMT_INT)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        style(ws.cell(row=r, column=5),
              '=IF($B$5="","",IF(B%d>=C%d,"ناجح","راسب"))' % (r, r), bg=CALC, align="center")
    r = 21
    for label, formula, fmt in (
            ("المجموع الكلي", '=IF($B$5="","",SUM(B13:B20))', FMT_INT),
            ("النسبة المئوية", '=IF($B$5="","",D21/%s!$D$23)' % ADM, FMT_PCT),
            ("التقدير العام", '=IF($B$5="","",INDEX(%s,%s))' % (rng(BASE, "Z"), m), None),
            ("حالة الطالب", '=IF($B$5="","",INDEX(%s,%s))' % (rng(BASE, "AA"), m), None)):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        style(ws.cell(row=r, column=1), label, bold=True, bg=LIGHT, align="center")
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
        style(ws.cell(row=r, column=4), formula, bold=True, bg=CALC, align="center", fmt=fmt)
        r += 1
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    style(ws.cell(row=r, column=1), '=IF($B$5="","",' + tafqeet("$D$21") + ")", bold=True, bg=GREEN,
          align="center")
    ws.row_dimensions[r].height = 30
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    style(ws.cell(row=r, column=1), "مدير المدرسة: ............................", size=11,
          bg=WHITE, align="center")
    ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
    style(ws.cell(row=r, column=5), "رئيس الكنترول: ............................", size=11,
          bg=WHITE, align="center")
    r += 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    style(ws.cell(row=r, column=1), '="تاريخ الطباعة: "&TEXT(NOW(),"yyyy/mm/dd  hh:mm")',
          size=10, color=MUTED, bg=LIGHT, align="center")
    print_setup(ws, landscape=False, area="A1:H%d" % (r + 1))
    protect(ws)


def build_blank(ws):
    widths(ws, {"A": 6, "B": 12, "C": 28})
    for i in range(9):
        ws.column_dimensions[L(4 + i)].width = 11
    section(ws, 4, "شيت رصد أعمال السنة (مفرغ للطباعة)", 12)
    heads = ["م", "كود الطالب", "الاسم رباعي"] + ["%s" % s for s in SUBJECTS] + ["المجموع"]
    table_header(ws, 5, heads, height=32)
    for r in range(6, 36):
        style(ws.cell(row=r, column=1), r - 5, bg=LIGHT, align="center", fmt=FMT_INT)
        for c in range(2, 13):
            style(ws.cell(row=r, column=c), None, bg=INPUT, align="center", locked=False,
                  fmt=FMT_SCORE if 4 <= c <= 11 else None)
        style(ws.cell(row=r, column=13), '=IF(COUNT(D%d:L%d)=0,"",SUM(D%d:L%d))'
              % (r, r, r, r), bg=CALC, align="center", fmt=FMT_SCORE)
    s = 38
    section(ws, s, "الشيت الورقي للرصد - الدرجات التحريرية (مفرغ للطباعة)", 12)
    table_header(ws, s + 1, heads, height=32)
    for r in range(s + 2, s + 32):
        style(ws.cell(row=r, column=1), r - s - 1, bg=LIGHT, align="center", fmt=FMT_INT)
        for c in range(2, 13):
            style(ws.cell(row=r, column=c), None, bg=INPUT, align="center", locked=False,
                  fmt=FMT_SCORE if 4 <= c <= 11 else None)
        style(ws.cell(row=r, column=13), '=IF(COUNT(D%d:L%d)=0,"",SUM(D%d:L%d))'
              % (r, r, r, r), bg=CALC, align="center", fmt=FMT_SCORE)
    ws.print_area = "A1:M%d" % (s + 32)
    print_setup(ws, title_rows="1:5")
    protect(ws)


def build_stat(ws):
    widths(ws, {"A": 16, "B": 14, "C": 12, "D": 12, "E": 12, "F": 12, "G": 12, "H": 12, "I": 13})
    section(ws, 4, "إحصاء النتيجة - إجمالي المقيدين والحاضرين والناجحين لكل صف", 9)
    table_header(ws, 5, ["الصف", "إجمالي المقيدين", "بنين", "بنات", "الحاضرون", "الغائبون",
                         "الناجحون", "الراسبون", "نسبة النجاح"], height=40)
    E, C, G, AA, A = (rng(BASE, x) for x in ("E", "C", "G", "AA", "A"))
    for i, g in enumerate(GRADES):
        r = 6 + i
        gref = "$A%d" % r
        style(ws.cell(row=r, column=1), g, bold=True, bg=LIGHT, align="center")
        for col, crit in ((2, '"<>"'), (3, '"بنين"'), (4, '"بنات"')):
            src = A if col == 2 else C
            style(ws.cell(row=r, column=col), '=COUNTIFS(%s,%s,%s,%s)' % (E, gref, src, crit),
                  bg=CALC, align="center", fmt=FMT_INT)
        for col, crit in ((5, '"مقيد"'), (6, '"غائب"')):
            style(ws.cell(row=r, column=col), '=COUNTIFS(%s,%s,%s,%s)' % (E, gref, G, crit),
                  bg=CALC, align="center", fmt=FMT_INT)
        for col, crit in ((7, '"ناجح"'), (8, '"باقٍ للإعادة"')):
            style(ws.cell(row=r, column=col), '=COUNTIFS(%s,%s,%s,%s)' % (E, gref, AA, crit),
                  bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=9), '=IFERROR(G%d/B%d,0)' % (r, r), bg=CALC,
              align="center", fmt=FMT_PCT)
    r = 9
    style(ws.cell(row=r, column=1), "جملة المدرسة", bold=True, bg=NAVY, color=WHITE, align="center")
    for c in range(2, 9):
        col = L(c)
        style(ws.cell(row=r, column=c), "=SUM(%s6:%s8)" % (col, col), bold=True, bg=LIGHT,
              align="center", fmt=FMT_INT)
    style(ws.cell(row=r, column=9), "=IFERROR(G9/B9,0)", bold=True, bg=LIGHT, align="center",
          fmt=FMT_PCT)
    s = 12
    section(ws, s, "إحصاء تفصيلي لكل مادة ولكل صف (بنين / بنات / جملة)", 9)
    table_header(ws, s + 1, ["المادة", "الصف", "عدد المتقدمين", "بنين", "بنات", "الناجحون",
                             "نسبة النجاح", "", ""], height=40)
    ws.merge_cells(start_row=s + 1, start_column=7, end_row=s + 1, end_column=9)
    row = s + 2
    for i, sub in enumerate(SUBJECTS):
        tot = "(%s+%s)" % (rng(BASE, work_col(i)), rng(BASE, exam_col(i)))
        pass_ref = "%s!$E$%d" % (ADM, adm_row(i))
        for g in GRADES:
            gref = "$B%d" % row
            style(ws.cell(row=row, column=1), sub, bold=True, bg=LIGHT, align="center")
            style(ws.cell(row=row, column=2), g, bg=LIGHT, align="center")
            style(ws.cell(row=row, column=3),
                  '=SUMPRODUCT((%s=%s)*(%s<>""))' % (E, gref, A), bg=CALC, align="center",
                  fmt=FMT_INT)
            style(ws.cell(row=row, column=4),
                  '=SUMPRODUCT((%s=%s)*(%s="بنين")*(%s<>""))' % (E, gref, C, A),
                  bg=CALC, align="center", fmt=FMT_INT)
            style(ws.cell(row=row, column=5),
                  '=SUMPRODUCT((%s=%s)*(%s="بنات")*(%s<>""))' % (E, gref, C, A),
                  bg=CALC, align="center", fmt=FMT_INT)
            style(ws.cell(row=row, column=6),
                  '=SUMPRODUCT((%s=%s)*(%s>=%s)*(%s<>""))' % (E, gref, tot, pass_ref, A),
                  bg=CALC, align="center", fmt=FMT_INT)
            style(ws.cell(row=row, column=7), '=IFERROR(F%d/C%d,0)' % (row, row), bg=CALC,
                  align="center", fmt=FMT_PCT)
            ws.merge_cells(start_row=row, start_column=7, end_row=row, end_column=9)
            row += 1
    data_bar(ws, "G%d:G%d" % (s + 2, row - 1))
    print_setup(ws, title_rows="1:5")
    protect(ws)


def build_guide(ws):
    widths(ws, {"A": 6, "B": 40, "C": 80})
    section(ws, 4, "دليل النسخ الاحتياطي والتصفير للعام الدراسي الجديد", 3)
    steps = [
        ("1", "أخذ نسخة احتياطية",
         "احفظ الملف باسم جديد يتضمن التاريخ (مثال: كنترول_2027_نسخة_مايو). لا تعمل Save على الملف الأصلي أثناء التصفير."),
        ("2", "فتح الحماية",
         "كل الأوراق محمية لحماية المعادلات. لفك الحماية: تبويب مراجعة (Review) ثم Unprotect Sheet. لا توجد كلمة سر."),
        ("3", "تصفير البيانات فقط",
         "امسح الخلايا ذات الخلفية الصفراء الفاتحة (الإدخال اليدوي) فقط في قاعدة_البيانات_والرصد، ولا تمسح الأعمدة المحسوبة ذات الخلفية الزرقاء."),
        ("4", "بداية عام جديد",
         "امسح محتوى الخلايا من الصف 5 إلى 204 في قاعدة البيانات فقط (Select ثم Delete)، بدون حذف الصفوف نفسها حتى تبقى المعادلات."),
        ("5", "تحديث البيانات الإدارية",
         "عدّل العام الدراسي والفصل الدراسي والدرجات العظمى والصغرى من ورقة البيانات_الإدارية."),
        ("6", "إعادة الحماية",
         "بعد الانتهاء: Review ثم Protect Sheet مع ترك الخيارات الافتراضية (تحديد الخلايا فقط)."),
        ("7", "التحقق قبل الطباعة",
         "تأكد أن لوحة الرئيسية تعرض أرقاماً صحيحة وأن عمود حالة الطالب لا يحتوي فراغات."),
        ("8", "أرشفة",
         "احتفظ بنسخة PDF من كل كشف مطبوع داخل مجلد أرشيف العام الدراسي."),
    ]
    table_header(ws, 5, ["م", "الخطوة", "التفاصيل"], height=30)
    for i, (n, t, d) in enumerate(steps):
        r = 6 + i
        style(ws.cell(row=r, column=1), n, bg=LIGHT, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=2), t, bold=True, bg=LIGHT, align="right")
        style(ws.cell(row=r, column=3), d, bg=INPUT, align="right", locked=False)
        ws.row_dimensions[r].height = 44
    s = 16
    section(ws, s, "ما يجب أن تمسحه وما يجب أن تحتفظ به", 3)
    table_header(ws, s + 1, ["#", "امسحه (إدخال يدوي)", "احتفظ به (معادلات محسوبة)"], height=30)
    keep = [
        ("أكواد وأسماء الطلاب ودرجاتهم", "المجموع والنسبة والتقدير وحالة الطالب ومواد الرسوب"),
        ("بيانات الموظفين والدرجات العظمى والصغرى", "أرقام الجلوس واللجان والأوائل والإحصاء"),
        ("بيانات المدرسة (تُعدّل لا تُمسح)", "كل المعادلات في أوراق النتائج وبيان النجاح"),
    ]
    for i, (a, b) in enumerate(keep):
        r = s + 2 + i
        style(ws.cell(row=r, column=1), i + 1, bg=LIGHT, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=2), a, bg=RED, align="right")
        style(ws.cell(row=r, column=3), b, bg=GREEN, align="right")
        ws.row_dimensions[r].height = 36
    print_setup(ws, landscape=False)
    protect(ws)


def build_home(ws):
    widths(ws, {"A": 21, "B": 19, "C": 16, "D": 14, "E": 16, "F": 14, "G": 16, "H": 14,
                "I": 16, "J": 14, "K": 18, "L": 16})
    header(ws, "نظام الكنترول المدرسي الشامل", "لوحة التحكم الرئيسية - جميع الأرقام محسوبة تلقائياً من قاعدة البيانات", 12)
    nav(ws, 3, [(NAV_LABEL[s], s) for s in SHEETS if s != HOME], 12)
    clock(ws, 5, 1, span=2, size=12)
    kpi(ws, 5, 3, "إجمالي المقيدين", '=COUNTIF(%s,"مقيد")' % rng(BASE, "G"), CALC, fmt=FMT_INT)
    kpi(ws, 5, 5, "الحاضرون (مقيد)", '=COUNTIF(%s,"مقيد")' % rng(BASE, "G"), GREEN, fmt=FMT_INT)
    kpi(ws, 5, 7, "الناجحون", '=COUNTIF(%s,"ناجح")' % rng(BASE, "AA"), GREEN, fmt=FMT_INT)
    kpi(ws, 5, 9, "الراسبون", '=COUNTIF(%s,"باقٍ للإعادة")' % rng(BASE, "AA"), RED, fmt=FMT_INT)
    kpi(ws, 5, 11, "نسبة النجاح العامة",
        '=IFERROR(COUNTIF(%s,"ناجح")/COUNTA(%s),0)' % (rng(BASE, "AA"), rng(BASE, "A")),
        CALC, fmt=FMT_PCT)
    section(ws, 9, "ملخص لكل صف دراسي", 12)
    table_header(ws, 10, ["الصف", "المقيدون", "بنين", "بنات", "الناجحون", "الراسبون",
                          "نسبة النجاح"], height=34)
    ws.merge_cells("G10:L10")
    for i, g in enumerate(GRADES):
        r = 11 + i
        gref = "$A%d" % r
        style(ws.cell(row=r, column=1), g, bold=True, bg=LIGHT, align="center")
        style(ws.cell(row=r, column=2), '=COUNTIFS(%s,%s,%s,"مقيد")'
              % (rng(BASE, "E"), gref, rng(BASE, "G")), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=3), '=COUNTIFS(%s,%s,%s,"بنين")'
              % (rng(BASE, "E"), gref, rng(BASE, "C")), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=4), '=COUNTIFS(%s,%s,%s,"بنات")'
              % (rng(BASE, "E"), gref, rng(BASE, "C")), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=5), '=COUNTIFS(%s,%s,%s,"ناجح")'
              % (rng(BASE, "E"), gref, rng(BASE, "AA")), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=6), '=COUNTIFS(%s,%s,%s,"باقٍ للإعادة")'
              % (rng(BASE, "E"), gref, rng(BASE, "AA")), bg=CALC, align="center", fmt=FMT_INT)
        style(ws.cell(row=r, column=7), '=IFERROR(E%d/B%d,0)' % (r, r), bg=CALC,
              align="center", fmt=FMT_PCT)
    data_bar(ws, "G11:G13")
    section(ws, 16, "الانتقال السريع بين وحدات النظام", 12)
    targets = [s for s in SHEETS if s != HOME]
    for i, name in enumerate(targets):
        r = 17 + i // 4
        c = 1 + (i % 4) * 3
        cell = ws.cell(row=r, column=c)
        ws.merge_cells(start_row=r, start_column=c, end_row=r, end_column=c + 2)
        style(cell, name.replace("_", " "), bold=True, size=11, color=WHITE, bg=NAVY_2,
              align="center")
        cell.hyperlink = Hyperlink(ref=cell.coordinate, location="'%s'!A1" % name, display=name)
        ws.row_dimensions[r].height = 28
    print_setup(ws, landscape=True)
    protect(ws)
