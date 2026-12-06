# -*- coding: utf-8 -*-
"""Real recalculation tests (LibreOffice headless). Run: python tests/test_workbooks.py"""
import glob, os, shutil, subprocess, sys, tempfile
import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "output_sheets")
HOME = "الرئيسية"
FAILS = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        FAILS.append(msg)


def recalc(path):
    d = tempfile.mkdtemp()
    subprocess.run(["soffice", "--headless", "--norestore", "--convert-to", "xlsx",
                    "--outdir", d, path], check=True, capture_output=True, timeout=180)
    return openpyxl.load_workbook(os.path.join(d, os.path.basename(path)), data_only=True)


def edited(src, edits):
    wb = openpyxl.load_workbook(src)
    for sheet, cell, val in edits:
        wb[sheet][cell] = val
    p = os.path.join(tempfile.mkdtemp(), "t.xlsx")
    wb.save(p)
    return p


def find(prefix):
    return glob.glob(os.path.join(OUT, prefix + "*"))[0]


def test_all_files():
    for f in sorted(glob.glob(os.path.join(OUT, "*.xlsx"))):
        wb = openpyxl.load_workbook(f)
        check(all(ws.sheet_view.rightToLeft for ws in wb.worksheets), "RTL on all sheets: " + os.path.basename(f))
        wv = recalc(f)
        errs = [(ws.title, c.coordinate, c.value) for ws in wv.worksheets for row in ws.iter_rows()
                for c in row if isinstance(c.value, str) and c.value.startswith("#") and c.value != "#"]
        check(not errs, "no formula errors: %s %s" % (os.path.basename(f), errs[:3]))


def attendance_summary(month, year=2026):
    src = find("02_")
    wv = recalc(edited(src, [(HOME, "B10", month), (HOME, "D10", year)]))
    s = wv["الملخص_الشهري"]
    return wv, [[s.cell(row=r, column=c).value for c in range(1, 12)] for r in range(6, 18)]


def test_attendance():
    import calendar
    for month, year in ((11, 2026), (2, 2027), (12, 2026)):
        wv, rows = attendance_summary(month, year)
        days = calendar.monthrange(year, month)[1]
        wd = sum(1 for d in range(1, days + 1) if calendar.weekday(year, month, d) not in (4, 5))
        tag = "%d/%d" % (month, year)
        check(all(r[2] == wd for r in rows), "%s working days = %d" % (tag, wd))
        # every counted status day must fall inside the month
        for r in rows:
            total = sum(r[3:8])
            check(total <= days, "%s emp %s status days (%d) <= days in month (%d)" % (tag, r[0], total, days))
        check(all(r[3] <= wd for r in rows), "%s present days never exceed working days" % tag)
        lg = wv["سجل_الحضور_اليومي"]
        last = 6 + days - 1
        check(lg.cell(row=last, column=4).value not in (None, ""), "%s log has date for day %d" % (tag, days))
        if days < 31:
            check(lg.cell(row=last + 1, column=4).value in (None, ""), "%s log day %d is blank" % (tag, days + 1))
    # Edge: day 31 marked present in a 30-day month must not be counted
    wv, rows = attendance_summary(11)
    check(rows[0][3] == 22, "Nov: emp1 present = 22; day 31 is excluded from the 30-day month")


def test_inventory():
    src = find("05_")
    wv = recalc(edited(src, [("حركة_المنصرف_صرف", "D6", 1001), ("حركة_المنصرف_صرف", "F6", 99999)]))
    # F max validation is 100000, so 99999 is allowed; must be flagged as over-balance
    check(wv["حركة_المنصرف_صرف"]["H6"].value and "تحذير" in wv["حركة_المنصرف_صرف"]["H6"].value,
          "inventory: over-balance issue flagged")
    card = wv["بطاقة_الأصناف_والأرصدة"]
    for r in range(6, 18):
        e, f, g, h = (card.cell(row=r, column=c).value for c in (5, 6, 7, 8))
        if r != 6:
            check(h == e + f - g, "inventory: balance = opening + in - out (row %d)" % r)


def test_payroll():
    wv = recalc(find("03_"))
    p = wv["كشف_الرواتب_التفصيلي"]
    for r in range(7, 19):
        v = lambda c: p.cell(row=r, column=c).value or 0
        gross = v(4) + v(5) + v(6) + v(7) + v(11) + v(12)
        ded = v(15) + v(17) + v(18) + v(19) + v(20)
        check(abs(v(13) - gross) < 0.01 and abs(v(21) - ded) < 0.01 and abs(v(22) - (gross - ded)) < 0.01,
              "payroll: gross/deductions/net consistent (row %d)" % r)
        hourly = round(v(4) / 30 / 8, 2)
        check(abs(v(8) - hourly) < 0.01, "payroll: hourly rate (row %d)" % r)
        check(abs(v(19) - round(v(4) * 0.11, 2)) < 0.01, "payroll: insurance 11%% (row %d)" % r)


if __name__ == "__main__":
    for t in (test_all_files, test_attendance, test_inventory, test_payroll):
        print("==", t.__name__)
        t()
    print("\nFAILED: %d" % len(FAILS) if FAILS else "\nALL PASSED")
    sys.exit(1 if FAILS else 0)
