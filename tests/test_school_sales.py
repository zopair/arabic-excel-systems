# -*- coding: utf-8 -*-
"""Deep scenario tests for the school (01) and sales (04) workbooks.
Expected values are computed independently in Python from the raw inputs, then compared
with the LibreOffice-recalculated workbook. Run: python tests/test_school_sales.py"""
import os, sys, datetime as dt
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import openpyxl
from test_workbooks import recalc, find, check, FAILS
from openpyxl.utils import get_column_letter as L

BASE, ADM, HOME = "قاعدة_البيانات_والرصد", "البيانات_الإدارية", "الرئيسية"
GR = ["الأول", "الثاني", "الثالث"]


def save(wb):
    import tempfile
    p = os.path.join(tempfile.mkdtemp(), "t.xlsx")
    wb.save(p)
    return p


def expected_school(ws_in):
    """Independent model of the school rules (pass mark 50/100 per subject, max total 800)."""
    out = {}
    for r in range(5, 205):
        code = ws_in.cell(row=r, column=1).value
        if code in (None, ""):
            continue
        sc = []
        for i in range(8):
            w = ws_in.cell(row=r, column=8 + 2 * i).value or 0
            e = ws_in.cell(row=r, column=9 + 2 * i).value or 0
            sc.append(w + e)
        total = sum(sc)
        pct = total / 800
        grade = ("ممتاز" if pct >= .85 else "جيد جداً" if pct >= .75 else "جيد" if pct >= .65
                 else "مقبول" if pct >= .5 else "دون المستوى")
        nf = sum(1 for s in sc if s < 50)
        status = "ناجح" if nf == 0 else "دور ثانٍ" if nf <= 2 else "باقٍ للإعادة"
        out[r] = dict(code=code, grade_cls=ws_in.cell(row=r, column=5).value, sc=sc,
                      total=total, pct=pct, grade=grade, nf=nf, status=status)
    return out


def rank_order(exp, grade=None):
    rows = [r for r in exp if grade in (None, exp[r]["grade_cls"])]
    return sorted(rows, key=lambda r: (-exp[r]["total"], r))


def test_school_demo():
    f = find("01_")
    wb_in = openpyxl.load_workbook(f)
    exp = expected_school(wb_in[BASE])
    wv = recalc(f)
    b = wv[BASE]
    bad = []
    for r, e in exp.items():
        got = (b.cell(row=r, column=24).value, b.cell(row=r, column=26).value,
               b.cell(row=r, column=27).value, b.cell(row=r, column=29).value)
        if (got[0] != e["total"] or got[1] != e["grade"] or got[2] != e["status"] or got[3] != e["nf"]):
            bad.append((r, got, (e["total"], e["grade"], e["status"], e["nf"])))
    check(not bad, "school: total/grade/status/fail-count match independent model for %d students %s" % (len(exp), bad[:2]))
    statuses = {e["status"] for e in exp.values()}
    check({"ناجح", "دور ثانٍ", "باقٍ للإعادة"} <= statuses, "school: demo covers pass / second-round / repeat cases")
    # overall rank
    order = rank_order(exp)
    bad = [(r, b.cell(row=r, column=30).value, i + 1) for i, r in enumerate(order)
           if b.cell(row=r, column=30).value != i + 1]
    check(not bad, "school: overall rank matches model %s" % bad[:3])
    # per-grade rank column AI = grade*1000+rank
    bad = []
    for g in GR:
        for i, r in enumerate(rank_order(exp, g)):
            want = (GR.index(g) + 1) * 1000 + i + 1
            if b.cell(row=r, column=35).value != want:
                bad.append((r, b.cell(row=r, column=35).value, want))
    check(not bad, "school: per-grade rank key matches model %s" % bad[:3])
    # ranking sheet (all)
    rk = wv["النتيجة_بالدرجات_والترتيب"]
    n = len(exp)
    got_codes = [rk.cell(row=7 + k, column=2).value for k in range(1, n + 1)]
    want_codes = [exp[r]["code"] for r in order]
    check(got_codes == want_codes, "school: ranking sheet lists students in descending total order")
    check(rk.cell(row=7 + n + 1, column=2).value in (None, ""), "school: ranking sheet has no extra rows after last student")
    # ranking sheet filtered by grade
    for g in GR:
        wb2 = openpyxl.load_workbook(f)
        wb2["النتيجة_بالدرجات_والترتيب"]["B5"] = g
        w2 = recalc(save(wb2))["النتيجة_بالدرجات_والترتيب"]
        want = [exp[r]["code"] for r in rank_order(exp, g)]
        got = [w2.cell(row=7 + k, column=2).value for k in range(1, len(want) + 1)]
        ranks = [w2.cell(row=7 + k, column=17).value for k in range(1, len(want) + 1)]
        check(got == want and ranks == list(range(1, len(want) + 1)) and
              w2.cell(row=7 + len(want) + 1, column=2).value in (None, ""),
              "school: ranking sheet filtered to grade %s correct (%d students)" % (g, len(want)))
        # degree sheet filtered by grade
        wb3 = openpyxl.load_workbook(f)
        wb3["النتيجة_بالدرجة_والتقدير"]["B5"] = g
        w3 = recalc(save(wb3))["النتيجة_بالدرجة_والتقدير"]
        codes = [w3.cell(row=7 + k, column=2).value for k in range(1, len(want) + 1)]
        want_seq = [exp[r]["code"] for r in sorted(exp) if exp[r]["grade_cls"] == g]
        check(codes == want_seq and w3.cell(row=7 + len(want) + 1, column=2).value in (None, ""),
              "school: degree sheet filtered to grade %s lists exactly that grade" % g)
    # top 10 / podium sheet
    tp = wv["الأوائل"]
    for bi, g in enumerate(GR):
        s = 4 + bi * 14
        want = [exp[r]["code"] for r in rank_order(exp, g)][:10]
        got = [tp.cell(row=s + 1 + k, column=2).value for k in range(1, 11)]
        got = [x for x in got if x not in (None, "")]
        check(got == want, "school: top-10 sheet for grade %s correct" % g)
    # second round sheet
    tr = wv["ترحيل_الدور_الثاني"]
    want = [exp[r]["code"] for r in sorted(exp) if exp[r]["status"] == "دور ثانٍ"]
    got = [tr.cell(row=5 + k, column=2).value for k in range(1, 51)]
    got = [x for x in got if x not in (None, "")]
    check(got == want, "school: second-round sheet lists exactly the second-round students (%d)" % len(want))
    # stats / home KPIs
    st = wv["إحصاء_النتيجة"]
    hm = wv[HOME]
    for i, g in enumerate(GR):
        rows = [r for r in exp if exp[r]["grade_cls"] == g]
        want_pass = sum(1 for r in rows if exp[r]["status"] == "ناجح")
        want_rep = sum(1 for r in rows if exp[r]["status"] == "باقٍ للإعادة")
        check(st.cell(row=6 + i, column=2).value == len(rows) and st.cell(row=6 + i, column=7).value == want_pass
              and st.cell(row=6 + i, column=8).value == want_rep, "school: stats row for grade %s" % g)
        check(hm.cell(row=11 + i, column=5).value == want_pass and hm.cell(row=11 + i, column=6).value == want_rep,
              "school: home grade summary for %s" % g)
    # per-subject stats
    row = 14
    ok = True
    for i in range(8):
        for g in GR:
            rows = [r for r in exp if exp[r]["grade_cls"] == g]
            if st.cell(row=row, column=3).value != len(rows) or \
               st.cell(row=row, column=6).value != sum(1 for r in rows if exp[r]["sc"][i] >= 50):
                ok = False
            row += 1
    check(ok, "school: per-subject applicants and passers match model")


def test_school_scenarios():
    f = find("01_")
    wb = openpyxl.load_workbook(f)
    b = wb[BASE]
    def put(r, scores):  # scores: list of 8 subject totals; put all in exam column (max 60) + work
        for i, s in enumerate(scores):
            w = min(40, s); e = s - w
            b.cell(row=r, column=8 + 2 * i, value=w)
            b.cell(row=r, column=9 + 2 * i, value=e)
    # new students in rows 41..46 (free rows after 36 demo students)
    cases = {
        41: ("الأول", [50] * 8, "ناجح", 0),                       # exactly on pass mark
        42: ("الأول", [49] + [50] * 7, "دور ثانٍ", 1),            # one below
        43: ("الأول", [49, 49] + [60] * 6, "دور ثانٍ", 2),        # two fails
        44: ("الأول", [49, 49, 49] + [90] * 5, "باقٍ للإعادة", 3),  # three fails
        45: ("الثاني", [85] * 8, "ناجح", 0),                      # 680/800 = 85% exactly -> ممتاز
        46: ("الثاني", [100] * 8, "ناجح", 0),                     # full marks
    }
    for r, (g, sc, st, nf) in cases.items():
        b.cell(row=r, column=1, value=2000 + r); b.cell(row=r, column=2, value="طالب اختبار %d" % r)
        b.cell(row=r, column=3, value="بنين"); b.cell(row=r, column=4, value="مسلم")
        b.cell(row=r, column=5, value=g); b.cell(row=r, column=6, value="أ"); b.cell(row=r, column=7, value="مقيد")
        put(r, sc)
    # tie scenario: rows 47 and 48 identical totals in grade الثالث, and equal to nothing else
    for r in (47, 48):
        b.cell(row=r, column=1, value=2000 + r); b.cell(row=r, column=2, value="تعادل %d" % r)
        b.cell(row=r, column=5, value="الثالث"); b.cell(row=r, column=7, value="مقيد")
        put(r, [100] * 8)
    # student with no scores entered at all
    b.cell(row=49, column=1, value=2049); b.cell(row=49, column=2, value="بدون درجات"); b.cell(row=49, column=5, value="الأول")
    b.cell(row=49, column=7, value="مقيد")
    wv = recalc(save(wb))
    b2 = wv[BASE]
    for r, (g, sc, st, nf) in cases.items():
        total = sum(sc)
        check(b2.cell(row=r, column=27).value == st and b2.cell(row=r, column=29).value == nf and
              b2.cell(row=r, column=24).value == total,
              "school scenario row %d: %s / fails=%d / total=%d (got %s %s %s)" % (
                  r, st, nf, total, b2.cell(row=r, column=27).value, b2.cell(row=r, column=29).value,
                  b2.cell(row=r, column=24).value))
    check(b2.cell(row=45, column=26).value == "ممتاز", "school: exactly 85%% is ممتاز (got %s)" % b2.cell(row=45, column=26).value)
    check(b2.cell(row=46, column=25).value == 1 or abs(b2.cell(row=46, column=25).value - 1) < 1e-9, "school: full marks = 100%")
    # failed-subject names for row 43
    check(b2.cell(row=43, column=28).value == "عربي إنجليزي", "school: failed subject names listed (got %r)" % b2.cell(row=43, column=28).value)
    # tie handling: both tied students must get distinct consecutive ranks, no duplicates / gaps across the grade
    rk = [b2.cell(row=r, column=30).value for r in range(5, 50) if b2.cell(row=r, column=1).value not in (None, "")]
    check(sorted(rk) == list(range(1, len(rk) + 1)), "school: overall ranks unique and gap-free with ties (n=%d)" % len(rk))
    r47, r48 = b2.cell(row=47, column=30).value, b2.cell(row=48, column=30).value
    check(abs(r47 - r48) == 1 and min(r47, r48) <= 2, "school: tied top students ranked 1 and 2 (got %s,%s)" % (r47, r48))
    # blank-score student must not be silently passed
    check(b2.cell(row=49, column=27).value == "باقٍ للإعادة" and b2.cell(row=49, column=24).value == 0,
          "school: student with no scores is not marked pass (got %s)" % b2.cell(row=49, column=27).value)
    # seat numbers unique
    seats = [b2.cell(row=r, column=31).value for r in range(5, 50) if b2.cell(row=r, column=1).value not in (None, "")]
    check(len(set(seats)) == len(seats), "school: seat numbers unique")
    # certificate sheet for a failing student and for full marks
    for code, want_status, want_total in ((2046, "ناجح", 800), (2044, "باقٍ للإعادة", sum([49] * 3 + [90] * 5))):
        wb2 = openpyxl.load_workbook(save(wb))
        wb2["بيان_النجاح"]["B5"] = code
        c = recalc(save(wb2))["بيان_النجاح"]
        check(c["D21"].value == want_total and c["D24"].value == want_status,
              "school: certificate for %d shows total %s and status %s (got %s, %s)" % (code, want_total, want_status, c["D21"].value, c["D24"].value))
        if code == 2046:
            check(abs((c["D22"].value or 0) - 1.0) < 1e-9, "school: certificate percentage for full marks = 100%% (got %s)" % c["D22"].value)
            check("ثمانمئة" in str(c["A25"].value), "school: tafqeet for 800 contains ثمانمئة (got %r)" % c["A25"].value)
    # home KPIs after additions
    exp = expected_school(wb[BASE])
    hm = wv[HOME]
    n_pass = sum(1 for e in exp.values() if e["status"] == "ناجح")
    kp = {c.coordinate: c.value for row in hm.iter_rows(min_row=5, max_row=7) for c in row if c.value is not None}
    check(n_pass in kp.values(), "school: home KPI passers = %d (KPIs: %s)" % (n_pass, list(kp.values())[:8]))


# ---------------------------------------------------------------- sales
LOG, BASES, STMT = "سجل_فواتير_المبيعات", "قاعدة_العملاء_والأصناف", "كشف_حساب_عميل"


def sales_model(wb_in):
    bs = wb_in[BASES]
    items = {bs.cell(row=r, column=1).value: (bs.cell(row=r, column=2).value, bs.cell(row=r, column=3).value,
             bs.cell(row=r, column=4).value) for r in range(6, 18)}
    lg = wb_in[LOG]
    inv = []
    for r in range(6, 66):
        no = lg.cell(row=r, column=1).value
        if no in (None, ""):
            continue
        cust = lg.cell(row=r, column=3).value
        item = lg.cell(row=r, column=5).value
        qty = lg.cell(row=r, column=8).value
        disc = lg.cell(row=r, column=10).value or 0
        pay = lg.cell(row=r, column=14).value
        name, cost, price = items[item]
        gross = round(price * qty, 2)
        net = max(0, gross - disc)
        vat = round(net * 0.14, 2)
        total = net + vat
        paid = lg.cell(row=r, column=15).value
        paid = 0 if pay == "آجل" else total  # demo rule: credit invoices unpaid, others fully paid
        inv.append(dict(row=r, no=no, cust=cust, item=item, item_name=name, qty=qty, net=net, vat=vat,
                        total=total, paid=paid, rem=max(0, total - paid), profit=round((price - cost) * qty - disc, 2),
                        pay=pay))
    return inv


def test_sales_demo():
    f = find("04_")
    wb_in = openpyxl.load_workbook(f)
    inv = sales_model(wb_in)
    wv = recalc(f)
    lg = wv[LOG]
    bad = []
    for v in inv:
        r = v["row"]
        got = (lg.cell(row=r, column=11).value, lg.cell(row=r, column=12).value, lg.cell(row=r, column=13).value,
               lg.cell(row=r, column=15).value, lg.cell(row=r, column=16).value, lg.cell(row=r, column=17).value)
        want = (v["net"], v["vat"], v["total"], v["paid"], v["rem"], v["profit"])
        if any(abs((g or 0) - w) > 0.011 for g, w in zip(got, want)):
            bad.append((r, got, want))
    check(not bad, "sales: net/VAT 14%%/total/paid/remaining/profit match model for %d invoices %s" % (len(inv), bad[:2]))
    hm = wv[HOME]
    vals = {c.coordinate: c.value for row in hm.iter_rows(min_row=6, max_row=8) for c in row if isinstance(c.value, (int, float))}
    tot = round(sum(v["total"] for v in inv), 2); paid = round(sum(v["paid"] for v in inv), 2)
    rem = round(sum(v["rem"] for v in inv), 2); prof = round(sum(v["profit"] for v in inv), 2)
    for name, w in (("sales total", tot), ("collected", paid), ("receivables", rem), ("profit", prof)):
        check(any(abs(x - w) < 0.02 for x in vals.values()), "sales: home KPI %s = %.2f" % (name, w))
    check(abs(tot - paid - rem) < 0.02, "sales: total = collected + receivables")
    # per item table
    for i in range(12):
        code = 1001 + i
        q = sum(v["qty"] for v in inv if v["item"] == code)
        s = round(sum(v["total"] for v in inv if v["item"] == code), 2)
        if hm.cell(row=11 + i, column=2).value != q or abs(hm.cell(row=11 + i, column=3).value - s) > 0.02:
            check(False, "sales: item table row %d" % code)
    check(True, "sales: item qty/value table checked for 12 items")
    qtys = {v["item_name"]: 0 for v in inv}
    for v in inv:
        qtys[v["item_name"]] += v["qty"]
    mx = max(qtys.values()); tops = [k for k, q in qtys.items() if q == mx]
    check(hm.cell(row=23, column=2).value in tops, "sales: top item = %s (got %s)" % (tops, hm.cell(row=23, column=2).value))
    # statement for every customer
    for code in range(201, 209):
        wb2 = openpyxl.load_workbook(f); wb2[STMT]["B5"] = code
        st = recalc(save(wb2))[STMT]
        mine = [v for v in inv if v["cust"] == code]
        t = round(sum(v["total"] for v in mine), 2); p = round(sum(v["paid"] for v in mine), 2)
        rm = round(sum(v["rem"] for v in mine), 2)
        got = (st["A8"].value, st["C8"].value, st["E8"].value, st["G8"].value)
        ok = all(abs((g or 0) - w) < 0.02 for g, w in zip(got, (t, p, rm, len(mine))))
        nos = [st.cell(row=11 + k, column=2).value for k in range(1, 31)]
        nos = [x for x in nos if x not in (None, "")]
        check(ok and nos == [v["no"] for v in mine][:30], "sales: statement customer %d: totals %s and %d invoice lines in order" % (code, got, len(nos)))
        lines_total = round(sum((st.cell(row=11 + k, column=6).value or 0) for k in range(1, 31)), 2)
        check(abs(lines_total - t) < 0.02 or len(mine) > 30, "sales: statement lines sum to header total for %d" % code)


def test_sales_scenarios():
    f = find("04_")
    wb = openpyxl.load_workbook(f)
    lg = wb[LOG]
    # Scenario A: customer 201 gets 45 invoices (more than the 30 statement lines)
    r = 6
    for k in range(60):
        lg.cell(row=6 + k, column=1, value=9000 + k); lg.cell(row=6 + k, column=2, value=dt.date(2026, 12, 1))
        lg.cell(row=6 + k, column=3, value=201 if k < 45 else 202)
        lg.cell(row=6 + k, column=5, value=1001); lg.cell(row=6 + k, column=8, value=1)
        lg.cell(row=6 + k, column=10, value=0); lg.cell(row=6 + k, column=14, value="آجل")
        lg.cell(row=6 + k, column=15, value=0)
    wb[STMT]["B5"] = 201
    st = recalc(save(wb))[STMT]
    one = 4200 * 1.14
    check(abs(st["A8"].value - 45 * one) < 0.05 and st["G8"].value == 45,
          "sales: 45-invoice customer header totals correct (got %s, %s)" % (st["A8"].value, st["G8"].value))
    nos = [st.cell(row=11 + k, column=2).value for k in range(1, 31)]
    check(all(n not in (None, "") for n in nos), "sales: statement shows first 30 of 45 invoices")
    # is the truncation disclosed anywhere on the sheet?
    texts = " ".join(str(c.value) for row in st.iter_rows() for c in row if isinstance(c.value, str))
    check("30" in texts or "أول" in texts, "sales: statement tells user only 30 lines are shown when customer has more (invoice count 45 > 30 lines)")
    # Scenario B: discount larger than invoice -> net 0, no negative tax; partial payment; unknown item code
    wb = openpyxl.load_workbook(f); lg = wb[LOG]
    lg["A46"] = 8001; lg["C46"] = 203; lg["E46"] = 1010; lg["H46"] = 2; lg["J46"] = 100000; lg["N46"] = "نقدي"; lg["O46"] = 0
    lg["A47"] = 8002; lg["C47"] = 203; lg["E47"] = 1004; lg["H47"] = 1; lg["J47"] = 0; lg["N47"] = "تحويل"; lg["O47"] = 10000
    w = recalc(save(wb))[LOG]
    check(w["K46"].value == 0 and w["L46"].value == 0 and w["M46"].value == 0 and w["P46"].value == 0,
          "sales: discount above invoice value gives zero net/tax/total (got %s %s %s)" % (w["K46"].value, w["L46"].value, w["M46"].value))
    check(abs(w["P47"].value - (14500 * 0 + 17800 * 1.14 - 10000)) < 0.02, "sales: partial payment remaining = %s" % w["P47"].value)
    check(abs(w["Q47"].value - (17800 - 14500)) < 0.02, "sales: profit = (price-cost)*qty - discount = %s" % w["Q47"].value)
    # Scenario C: change a price in the item table -> flows to invoice, home KPI, statement
    wb = openpyxl.load_workbook(f)
    wb[BASES]["D6"] = 5000  # item 1001 price 4200 -> 5000
    wv = recalc(save(wb))
    inv = [v for v in sales_model(openpyxl.load_workbook(f)) if v["item"] == 1001]
    w = wv[LOG]
    r1 = inv[0]["row"]
    check(w.cell(row=r1, column=7).value == 5000 and abs(w.cell(row=r1, column=11).value - (5000 * inv[0]["qty"] - (w.cell(row=r1, column=10).value or 0))) < 0.01,
          "sales: price change in item table flows into invoices")
    # Scenario D: customer with no invoices
    wb = openpyxl.load_workbook(f)
    wb[BASES].cell(row=CD, column=1).value = 209 if False else wb[BASES].cell(row=CD, column=1).value
    lg = wb[LOG]
    for r in range(6, 66):
        if lg.cell(row=r, column=3).value == 208:
            lg.cell(row=r, column=3).value = 207
    wb[STMT]["B5"] = 208
    st = recalc(save(wb))[STMT]
    check((st["A8"].value or 0) == 0 and (st["G8"].value or 0) == 0 and st["B12"].value in (None, ""),
          "sales: customer with no invoices shows zeros and empty lines")


CD = 6 + 12 - 1 + 4 + 1

if __name__ == "__main__":
    for t in (test_school_demo, test_school_scenarios, test_sales_demo, test_sales_scenarios):
        print("==", t.__name__)
        t()
    print("\nFAILED: %d" % len(FAILS) if FAILS else "\nALL PASSED")
    for m in FAILS:
        print(" -", m)
    sys.exit(1 if FAILS else 0)
