# -*- coding: utf-8 -*-
"""يشغَّل من مجلد src:  python generate_all.py [مسار_الإخراج]
يولِّد ملفات Excel الخمسة داخل مجلد output_sheets (أو المسار الممرر)."""
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from school import build_school
from attendance import build_attendance
from payroll import build_payroll_wb
from sales import build_sales_wb
from inventory import build_inventory_wb

FILES = [
    ("01_نظام_الكنترول_المدرسي_الشامل.xlsx", build_school),
    ("02_كشف_الحضور_والانصراف.xlsx", build_attendance),
    ("03_مسير_الرواتب_والأجور.xlsx", build_payroll_wb),
    ("04_نظام_إدارة_المبيعات.xlsx", build_sales_wb),
    ("05_نظام_إدارة_المخازن.xlsx", build_inventory_wb),
]


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))), "output_sheets")
    os.makedirs(out, exist_ok=True)
    for name, builder in FILES:
        path = os.path.join(out, name)
        builder(path)
        print("تم التوليد:", path)
    print("اكتمل توليد الملفات الخمسة في:", out)


if __name__ == "__main__":
    main()
