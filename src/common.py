# -*- coding: utf-8 -*-
"""أدوات مشتركة لتوليد ملفات Excel العربية (RTL) - openpyxl."""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule, ColorScaleRule
from openpyxl.chart import BarChart, PieChart, Reference

# ---------------- لوحة الألوان ----------------
NAVY = "1B365D"        # كحلي داكن - رؤوس الجداول
NAVY_2 = "2E4F7A"      # كحلي أفتح - شريط التنقل
LIGHT = "F4F6F9"       # رمادي مزرق فاتح - خلفيات
INPUT = "FFFDF0"       # أصفر باهت جداً - إدخال يدوي
CALC = "EBF3FA"        # أزرق ثلجي - نتائج محسوبة
GREEN = "E8F5E9"       # أخضر نعناعي فاتح - نجاح/ربح
RED = "FFEBEE"         # أحمر وردي فاتح - رسوب/عجز
YELLOW = "FFF9C4"
WHITE = "FFFFFF"
DARK = "1F2933"
MUTED = "5B6B7B"
BORDER_C = "C9D2DC"

FONT_NAME = "Tahoma"

FMT_MONEY = '#,##0.00'
FMT_INT = '#,##0'
FMT_PCT = '0.0%'
FMT_DATE = 'yyyy/mm/dd'
FMT_TIME = 'hh:mm'
FMT_DATETIME = 'yyyy/mm/dd hh:mm AM/PM'
FMT_SCORE = '0.0'

_thin = Side(style="thin", color=BORDER_C)
BORDER = Border(left=_thin, right=_thin, top=_thin, bottom=_thin)


def new_wb():
    wb = Workbook()
    wb.remove(wb.active)
    wb.calculation.fullCalcOnLoad = True
    return wb


def add_sheet(wb, title, tab_color=NAVY):
    ws = wb.create_sheet(title)
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab_color
    return ws


def style(cell, value=None, bold=False, size=11, color=DARK, bg=None, fmt=None,
          align="right", valign="center", wrap=True, border=True, locked=None,
          italic=False):
    if value is not None:
        cell.value = value
    cell.font = Font(name=FONT_NAME, size=size, bold=bold, color=color, italic=italic)
    if bg:
        cell.fill = PatternFill("solid", start_color=bg, end_color=bg)
    cell.alignment = Alignment(horizontal=align, vertical=valign, wrap_text=wrap,
                               readingOrder=2)
    if fmt:
        cell.number_format = fmt
    if border:
        cell.border = BORDER
    if locked is not None:
        cell.protection = Protection(locked=locked)
    return cell


def header(ws, title, subtitle, ncols, start_row=1):
    last = get_column_letter(ncols)
    ws.merge_cells("A%d:%s%d" % (start_row, last, start_row))
    style(ws.cell(row=start_row, column=1), title, bold=True, size=16,
          color=WHITE, bg=NAVY, align="center")
    ws.row_dimensions[start_row].height = 36
    if subtitle:
        r = start_row + 1
        ws.merge_cells("A%d:%s%d" % (r, last, r))
        style(ws.cell(row=r, column=1), subtitle, size=10, color=WHITE,
              bg=NAVY_2, align="center")
        ws.row_dimensions[r].height = 22


def nav(ws, row, links, ncols=None):
    """شريط تنقل: قائمة (اسم الزر، اسم الورقة)."""
    for i, (label, target) in enumerate(links):
        c = ws.cell(row=row, column=1 + i)
        style(c, label, bold=True, size=9, color=WHITE, bg=NAVY_2, align="center")
        c.hyperlink = Hyperlink(ref=c.coordinate, location="'%s'!A1" % target,
                                display=label)
    ws.row_dimensions[row].height = 44


def section(ws, row, text, ncols, start_col=1):
    last = get_column_letter(start_col + ncols - 1)
    ws.merge_cells("%s%d:%s%d" % (get_column_letter(start_col), row, last, row))
    style(ws.cell(row=row, column=start_col), text, bold=True, size=12,
          color=NAVY, bg=LIGHT, align="right")
    ws.row_dimensions[row].height = 26


def table_header(ws, row, headers, start_col=1, height=38):
    for i, h in enumerate(headers):
        style(ws.cell(row=row, column=start_col + i), h, bold=True, size=11,
              color=WHITE, bg=NAVY, align="center")
    ws.row_dimensions[row].height = height


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def kpi(ws, row, col, label, formula, bg=CALC, color=DARK, fmt=None, span=2):
    c1 = ws.cell(row=row, column=col)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    style(c1, label, bold=True, size=10, color=WHITE, bg=NAVY, align="center")
    v = ws.cell(row=row + 1, column=col)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + span - 1)
    style(v, formula, bold=True, size=16, color=color, bg=bg, align="center", fmt=fmt)
    ws.row_dimensions[row].height = 24
    ws.row_dimensions[row + 1].height = 32


def clock(ws, row, col, span=2, label="التاريخ والوقت الآن", size=12):
    """خانة الساعة والتاريخ الحي."""
    c1 = ws.cell(row=row, column=col)
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col + span - 1)
    style(c1, label, bold=True, size=10, color=WHITE, bg=NAVY_2, align="center")
    v = ws.cell(row=row + 1, column=col)
    ws.merge_cells(start_row=row + 1, start_column=col, end_row=row + 1, end_column=col + span - 1)
    style(v, "=NOW()", bold=True, size=size, color=NAVY, bg=INPUT, align="center",
          fmt=FMT_DATETIME)
    b = ws.cell(row=row + 2, column=col)
    ws.merge_cells(start_row=row + 2, start_column=col, end_row=row + 2, end_column=col + span - 1)
    style(b, "يتحدث تلقائياً عند كل إعادة حساب أو فتح للملف", size=9, color=MUTED,
          bg=INPUT, align="center")
    ws.row_dimensions[row].height = 22
    ws.row_dimensions[row + 1].height = 28
    ws.row_dimensions[row + 2].height = 18


def list_dv(ws, options, rng, prompt=None, title="قائمة"):
    formula = '"' + ",".join(options) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showDropDown=False)
    dv.error = "القيمة غير مسموح بها. اختر من القائمة المنسدلة."
    dv.errorTitle = "قيمة غير صحيحة"
    dv.prompt = prompt or "اختر قيمة من القائمة"
    dv.promptTitle = title
    dv.showErrorMessage = True
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def formula_dv(ws, source_formula, rng, prompt=None):
    dv = DataValidation(type="list", formula1=source_formula, allow_blank=True,
                        showDropDown=False)
    dv.error = "اختر قيمة من القائمة المنسدلة."
    dv.errorTitle = "قيمة غير صحيحة"
    dv.prompt = prompt or "اختر من القائمة"
    dv.showErrorMessage = True
    dv.showInputMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def num_dv(ws, rng, lo=0, hi=None, decimal=True):
    dv = DataValidation(type="decimal" if decimal else "whole",
                        operator="between", formula1=str(lo),
                        formula2=str(hi) if hi is not None else None,
                        allow_blank=True)
    dv.error = "أدخل رقماً في الحدود المسموحة."
    dv.errorTitle = "قيمة خارج الحدود"
    dv.showErrorMessage = True
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def protect(ws, allow_filter=True):
    p = ws.protection
    p.sheet = True
    p.enable()
    p.formatCells = False
    p.formatColumns = False
    p.formatRows = False
    p.insertRows = False
    p.insertColumns = False
    p.sort = not allow_filter
    p.autoFilter = not allow_filter
    p.selectLockedCells = False
    p.selectUnlockedCells = False


def print_setup(ws, landscape=True, title_rows=None, area=None, paper=None, fit_w=1):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = paper or ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_w
    ws.page_setup.fitToHeight = 0
    if title_rows:
        ws.print_title_rows = title_rows
    if area:
        ws.print_area = area
    ws.print_options.horizontalCentered = True


def red_if(ws, rng, formula, text_color="B71C1C", bg=RED):
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[formula], fill=PatternFill("solid", start_color=bg,
                                                             end_color=bg),
                         font=Font(name=FONT_NAME, color=text_color, bold=True),
                         stopIfTrue=False))


def green_if(ws, rng, formula, text_color="1B5E20", bg=GREEN):
    ws.conditional_formatting.add(
        rng, FormulaRule(formula=[formula], fill=PatternFill("solid", start_color=bg,
                                                             end_color=bg),
                         font=Font(name=FONT_NAME, color=text_color, bold=True),
                         stopIfTrue=False))


def equals_rule(ws, rng, value, bg, color=DARK):
    ws.conditional_formatting.add(
        rng, CellIsRule(operator="equal", formula=['"%s"' % value],
                        fill=PatternFill("solid", start_color=bg, end_color=bg),
                        font=Font(name=FONT_NAME, color=color, bold=True)))


def data_bar(ws, rng, color="5B9BD5"):
    ws.conditional_formatting.add(rng, DataBarRule(start_type="num", start_value=0,
                                                   end_type="num", end_value=1,
                                                   color=color, showValue=True))
