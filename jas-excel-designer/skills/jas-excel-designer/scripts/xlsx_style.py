"""jas-excel-designer style helpers (openpyxl).

Import from a build script:

    import sys; sys.path.insert(0, "<skill>/scripts")
    from xlsx_style import *

    wb = new_workbook()
    t = THEMES["ocean"]
    ws = wb.active; ws.title = "Dashboard"
    title_block(ws, "Monthly Budget 2027", "All amounts in INR", t)
    ...
    finish_workbook(wb, "out.xlsx")

Everything here writes plain Excel features (fills, fonts, borders, number
formats, conditional formats, data validation, charts), so files open the
same in Excel, Google Sheets, LibreOffice and Numbers.
"""

from openpyxl import Workbook
from openpyxl.chart import BarChart, DoughnutChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import (
    CellIsRule,
    ColorScaleRule,
    DataBarRule,
    FormulaRule,
    IconSetRule,
)
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

# ---------------------------------------------------------------------------
# Themes. Each has: primary (headers, title), accent (KPI values, highlights),
# light (zebra band), mid (sub-headers, totals), dark (title text on light bg),
# good / bad / warn (status), input (fill for cells the user types in),
# series (chart colours, in order), font.
# Keep in sync with references/themes.md.
# ---------------------------------------------------------------------------
THEMES = {
    "corporate": dict(primary="1F3864", accent="2E75B6", light="EEF3FA", mid="D6E2F3",
                      dark="1F3864", good="2E7D32", bad="C62828", warn="EF6C00",
                      input="FFF8E1",
                      series=["1F3864", "2E75B6", "9DC3E6", "F4B183", "A9D18E", "FFD966", "7F7F7F", "C55A11"],
                      font="Calibri"),
    "ocean":     dict(primary="0B4F6C", accent="01BAEF", light="EAF7FB", mid="CDEFF8",
                      dark="0B4F6C", good="20A39E", bad="E4572E", warn="F3A712",
                      input="FFF8E1",
                      series=["0B4F6C", "01BAEF", "20A39E", "F3A712", "E4572E", "7D5BA6", "8AC926", "1982C4"],
                      font="Calibri"),
    "emerald":   dict(primary="1B5E20", accent="43A047", light="EEF7EE", mid="D3EBD4",
                      dark="1B5E20", good="2E7D32", bad="C62828", warn="F9A825",
                      input="FFF8E1",
                      series=["1B5E20", "43A047", "A5D6A7", "FFB300", "6D4C41", "26A69A", "5C6BC0", "EC407A"],
                      font="Calibri"),
    "sunset":    dict(primary="7B2D26", accent="F46036", light="FDF1EC", mid="FAD9CC",
                      dark="7B2D26", good="2E933C", bad="C0392B", warn="F6AE2D",
                      input="FFFBEA",
                      series=["7B2D26", "F46036", "F6AE2D", "2E933C", "33658A", "86BBD8", "9B5DE5", "6C757D"],
                      font="Calibri"),
    "royal":     dict(primary="3C1A78", accent="7E57C2", light="F3EEFA", mid="E1D5F3",
                      dark="3C1A78", good="2E7D32", bad="C62828", warn="FB8C00",
                      input="FFF8E1",
                      series=["3C1A78", "7E57C2", "B39DDB", "26A69A", "FFCA28", "EF5350", "5C6BC0", "8D6E63"],
                      font="Calibri"),
    "festive":   dict(primary="8E1B5A", accent="FF6F00", light="FFF4E5", mid="FFE0B2",
                      dark="8E1B5A", good="2E7D32", bad="C62828", warn="FFA000",
                      input="FFFDE7",
                      series=["8E1B5A", "FF6F00", "FFC107", "00897B", "3949AB", "D81B60", "7CB342", "5D4037"],
                      font="Calibri"),
    "mono":      dict(primary="212121", accent="455A64", light="F5F5F5", mid="E0E0E0",
                      dark="212121", good="2E7D32", bad="C62828", warn="EF6C00",
                      input="FFF8E1",
                      series=["212121", "616161", "9E9E9E", "BDBDBD", "455A64", "90A4AE", "CFD8DC", "37474F"],
                      font="Calibri"),
    "midnight":  dict(primary="0F172A", accent="38BDF8", light="F1F5F9", mid="E2E8F0",
                      dark="0F172A", good="16A34A", bad="DC2626", warn="F59E0B",
                      input="FEF9C3",
                      series=["0F172A", "38BDF8", "A78BFA", "34D399", "F59E0B", "F472B6", "FB7185", "64748B"],
                      font="Calibri"),
}

# Number formats. Indian grouping (12,34,567) needs the conditional format below.
FMT = {
    "int": "#,##0",
    "num": "#,##0.00",
    "pct": "0.0%",
    "inr": "[>=10000000]\u20b9#\\,##\\,##\\,##0;[>=100000]\u20b9#\\,##\\,##0;\u20b9#,##0",
    "inr_plain": "\u20b9#,##0",
    "usd": "$#,##0",
    "usd2": "$#,##0.00",
    "eur": "\u20ac#,##0",
    "aud": "A$#,##0",
    "acct": '_(* #,##0_);_(* (#,##0);_(* "-"??_);_(@_)',
    "date": "dd-mmm-yyyy",
    "month": "mmm-yy",
    "neg_red": "#,##0;[Red]-#,##0",
}

THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
NO_GRID_BORDER = Border(bottom=Side(style="thin", color="E6E6E6"))


def fill(hex_):
    return PatternFill("solid", start_color=hex_, end_color=hex_)


def new_workbook():
    wb = Workbook()
    return wb


def setup_sheet(ws, theme, widths=None, gridlines=False, zoom=100, tab=True):
    """Hide gridlines, set zoom, colour the tab, set column widths {"A": 12, ...}."""
    ws.sheet_view.showGridLines = gridlines
    ws.sheet_view.zoomScale = zoom
    if tab:
        ws.sheet_properties.tabColor = theme["primary"]
    for col, w in (widths or {}).items():
        ws.column_dimensions[col].width = w


def title_block(ws, title, subtitle, theme, width_cols=8, row=1):
    """Big banner title across width_cols columns, subtitle under it. Returns next free row."""
    last = get_column_letter(width_cols)
    ws.merge_cells(f"A{row}:{last}{row}")
    c = ws[f"A{row}"]
    c.value = title
    c.font = Font(name=theme["font"], size=18, bold=True, color="FFFFFF")
    c.fill = fill(theme["primary"])
    c.alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[row].height = 34
    for col in range(2, width_cols + 1):
        ws.cell(row=row, column=col).fill = fill(theme["primary"])
    if subtitle:
        ws.merge_cells(f"A{row+1}:{last}{row+1}")
        s = ws[f"A{row+1}"]
        s.value = subtitle
        s.font = Font(name=theme["font"], size=10, italic=True, color="595959")
        s.alignment = Alignment(indent=1)
        ws.row_dimensions[row + 1].height = 18
        return row + 3
    return row + 2


def section_label(ws, cell, text, theme):
    c = ws[cell]
    c.value = text
    c.font = Font(name=theme["font"], size=12, bold=True, color=theme["dark"])


def header_row(ws, row, col, headers, theme, height=22):
    """Write a styled header row starting at (row, col)."""
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col + i, value=h)
        c.font = Font(name=theme["font"], bold=True, color="FFFFFF")
        c.fill = fill(theme["primary"])
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    ws.row_dimensions[row].height = height


def style_table(ws, first_row, last_row, first_col, last_col, theme,
                formats=None, zebra=True, input_cols=None, autofilter=True):
    """Style a data block (no header). formats: {col_index: FMT key or format string}.
    input_cols: column indexes the user types into (get the input fill)."""
    formats = formats or {}
    input_cols = set(input_cols or [])
    for r in range(first_row, last_row + 1):
        band = zebra and (r - first_row) % 2 == 1
        for ci in range(first_col, last_col + 1):
            c = ws.cell(row=r, column=ci)
            c.border = BORDER
            c.font = Font(name=theme["font"], size=10,
                          color="1F4E9E" if ci in input_cols else "000000")
            if ci in input_cols:
                c.fill = fill(theme["input"])
            elif band:
                c.fill = fill(theme["light"])
            if ci in formats:
                c.number_format = FMT.get(formats[ci], formats[ci])
    if autofilter:
        ws.auto_filter.ref = (f"{get_column_letter(first_col)}{first_row - 1}:"
                              f"{get_column_letter(last_col)}{last_row}")


def total_row(ws, row, first_col, last_col, theme, label="Total", sum_cols=(),
              data_first=None, data_last=None, fmt=None, func="SUM"):
    """Totals row with SUM (or other) formulas over data_first..data_last."""
    ws.cell(row=row, column=first_col, value=label)
    for ci in range(first_col, last_col + 1):
        c = ws.cell(row=row, column=ci)
        c.font = Font(name=theme["font"], bold=True, color=theme["dark"])
        c.fill = fill(theme["mid"])
        c.border = Border(top=Side(style="medium", color=theme["primary"]),
                          bottom=Side(style="double", color=theme["primary"]))
    for ci in sum_cols:
        L = get_column_letter(ci)
        c = ws.cell(row=row, column=ci, value=f"={func}({L}{data_first}:{L}{data_last})")
        if fmt:
            c.number_format = FMT.get(fmt, fmt)


def kpi_tile(ws, top_left, label, formula, theme, fmt="int", width=2, color=None):
    """A KPI card: label on top, big value below, across `width` columns.
    top_left like "B4". Uses 3 rows: label, value, spacer."""
    from openpyxl.utils.cell import coordinate_from_string, column_index_from_string
    col_l, row = coordinate_from_string(top_left)
    c0 = column_index_from_string(col_l)
    c1 = c0 + width - 1
    L0, L1 = get_column_letter(c0), get_column_letter(c1)
    color = color or theme["accent"]
    ws.merge_cells(f"{L0}{row}:{L1}{row}")
    ws.merge_cells(f"{L0}{row+1}:{L1}{row+1}")
    lab = ws[f"{L0}{row}"]
    lab.value = label.upper()
    lab.font = Font(name=theme["font"], size=9, bold=True, color="FFFFFF")
    lab.alignment = Alignment(horizontal="center", vertical="center")
    val = ws[f"{L0}{row+1}"]
    val.value = formula
    val.font = Font(name=theme["font"], size=20, bold=True, color=color)
    val.alignment = Alignment(horizontal="center", vertical="center")
    val.number_format = FMT.get(fmt, fmt)
    for ci in range(c0, c1 + 1):
        ws.cell(row=row, column=ci).fill = fill(color)
        ws.cell(row=row + 1, column=ci).fill = fill(theme["light"])
        ws.cell(row=row + 1, column=ci).border = Border(
            bottom=Side(style="medium", color=color))
    ws.row_dimensions[row].height = 20
    ws.row_dimensions[row + 1].height = 38


def add_list_validation(ws, cell_range, options_or_range, prompt=None):
    """Dropdown. options_or_range: list of strings, or a range like "=Lists!$A$2:$A$10"."""
    if isinstance(options_or_range, (list, tuple)):
        f = '"' + ",".join(options_or_range) + '"'
    else:
        f = options_or_range
    dv = DataValidation(type="list", formula1=f, allow_blank=True)
    if prompt:
        dv.prompt, dv.showInputMessage = prompt, True
    dv.error, dv.errorTitle, dv.showErrorMessage = "Pick a value from the list.", "Invalid", True
    ws.add_data_validation(dv)
    for part in cell_range.split():  # "A2:A50" or several: "G6 G9"
        dv.add(part)
    return dv


def add_number_validation(ws, cell_range, min_v=0, max_v=None, decimal=True):
    kind = "decimal" if decimal else "whole"
    if max_v is None:
        dv = DataValidation(type=kind, operator="greaterThanOrEqual", formula1=str(min_v))
    else:
        dv = DataValidation(type=kind, operator="between", formula1=str(min_v), formula2=str(max_v))
    dv.error, dv.showErrorMessage = "Enter a valid number.", True
    ws.add_data_validation(dv)
    dv.add(cell_range)
    return dv


# ---- conditional formatting presets ---------------------------------------
def cf_data_bar(ws, rng, theme):
    ws.conditional_formatting.add(rng, DataBarRule(start_type="min", end_type="max",
                                                   color=theme["accent"], showValue=True))


def cf_heatmap(ws, rng, theme, reverse=False):
    lo, hi = ("F8696B", "63BE7B") if not reverse else ("63BE7B", "F8696B")
    ws.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color=lo,
                                                      mid_type="percentile", mid_value=50,
                                                      mid_color="FFEB84",
                                                      end_type="max", end_color=hi))


def cf_two_color(ws, rng, theme):
    ws.conditional_formatting.add(rng, ColorScaleRule(start_type="min", start_color="FFFFFF",
                                                      end_type="max", end_color=theme["accent"]))


def cf_traffic_icons(ws, rng, low=0.33, high=0.67):
    ws.conditional_formatting.add(rng, IconSetRule("3TrafficLights1", "percent",
                                                   [0, int(low * 100), int(high * 100)]))


def cf_negative_red(ws, rng, theme):
    ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=["0"],
                                                  font=Font(color=theme["bad"], bold=True)))


def cf_status(ws, rng, mapping, theme):
    """mapping: {"Done": "good", "Late": "bad", "In progress": "warn"} -> coloured pill fill."""
    first = rng.split(":")[0].replace("$", "")
    for text, key in mapping.items():
        col = theme.get(key, key)
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f'{first}="{text}"'], fill=fill(col),
            font=Font(color="FFFFFF", bold=True)))


def cf_row_highlight(ws, rng, formula, theme, key="warn"):
    """Highlight whole rows where formula (relative to the first row, e.g. '$F5<TODAY()') is true."""
    ws.conditional_formatting.add(rng, FormulaRule(formula=[formula],
                                                   fill=fill(theme["light"]),
                                                   font=Font(color=theme[key], bold=True)))


# ---- charts ----------------------------------------------------------------
def _color_series(chart, theme, line=False):
    for i, s in enumerate(chart.series):
        col = theme["series"][i % len(theme["series"])]
        if line:
            s.graphicalProperties.line.solidFill = col
            s.graphicalProperties.line.width = 28000
            s.smooth = False
        else:
            s.graphicalProperties.solidFill = col
            s.graphicalProperties.line.solidFill = col


def bar_chart(ws, anchor, data_ws, cats, data, title, theme, horizontal=False,
              stacked=False, width=16, height=8, y_title=None, y_max=None, y_fmt=None):
    """cats/data: (min_col, min_row, max_col, max_row) tuples on data_ws. data includes header row."""
    ch = BarChart()
    ch.type = "bar" if horizontal else "col"
    ch.title, ch.style = title, 10
    if stacked:
        ch.grouping, ch.overlap = "stacked", 100
    ch.add_data(Reference(data_ws, *_ref(data)), titles_from_data=True)
    ch.set_categories(Reference(data_ws, *_ref(cats)))
    ch.width, ch.height = width, height
    if y_title:
        ch.y_axis.title = y_title
    ch.y_axis.majorGridlines = None
    if horizontal:  # list top-to-bottom in the same order as the table
        ch.x_axis.scaling.orientation = "maxMin"
    if y_max is not None:
        ch.y_axis.scaling.min, ch.y_axis.scaling.max = 0, y_max
    if y_fmt:
        ch.y_axis.number_format = FMT.get(y_fmt, y_fmt)
    ch.x_axis.delete = ch.y_axis.delete = False
    _color_series(ch, theme)
    if len(ch.series) == 1:
        ch.legend = None
    ws.add_chart(ch, anchor)
    return ch


def line_chart(ws, anchor, data_ws, cats, data, title, theme, width=16, height=8, y_title=None):
    ch = LineChart()
    ch.title, ch.style = title, 12
    ch.add_data(Reference(data_ws, *_ref(data)), titles_from_data=True)
    ch.set_categories(Reference(data_ws, *_ref(cats)))
    ch.width, ch.height = width, height
    if y_title:
        ch.y_axis.title = y_title
    ch.x_axis.delete = ch.y_axis.delete = False  # openpyxl 3.1 hides axes in Excel otherwise
    _color_series(ch, theme, line=True)
    ws.add_chart(ch, anchor)
    return ch


def donut_chart(ws, anchor, data_ws, cats, data, title, theme, width=10, height=8, pie=False):
    from openpyxl.chart.series import DataPoint
    ch = PieChart() if pie else DoughnutChart()
    ch.title = title
    if not pie:
        ch.holeSize = 55
    ch.add_data(Reference(data_ws, *_ref(data)), titles_from_data=True)
    ch.set_categories(Reference(data_ws, *_ref(cats)))
    ch.width, ch.height = width, height
    s = ch.series[0]
    n = cats[3] - cats[1] + 1
    for i in range(n):
        pt = DataPoint(idx=i)
        pt.graphicalProperties.solidFill = theme["series"][i % len(theme["series"])]
        pt.graphicalProperties.line.solidFill = "FFFFFF"
        s.dPt.append(pt)
    ws.add_chart(ch, anchor)
    return ch


def _ref(t):
    min_col, min_row, max_col, max_row = t
    return dict(min_col=min_col, min_row=min_row, max_col=max_col, max_row=max_row).values()


# ---- names, print, finish --------------------------------------------------
def name_range(wb, name, ref):
    """Workbook-level named range, e.g. name_range(wb, "TaxRate", "Inputs!$C$5")."""
    wb.defined_names[name] = DefinedName(name, attr_text=ref)


def print_setup(ws, landscape=True, fit_width=True, repeat_rows=None, area=None):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    if fit_width:
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    if repeat_rows:
        ws.print_title_rows = repeat_rows
    if area:
        ws.print_area = area
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4


def readme_sheet(wb, title, purpose, how_to, theme, version="v1.0", date="", sheets=None):
    """First tab: what the file is, how to use it, colour key, sheet map."""
    ws = wb.create_sheet("README", 0)
    setup_sheet(ws, theme, widths={"A": 3, "B": 24, "C": 70})
    r = title_block(ws, title, f"{version}  \u00b7  {date}", theme, width_cols=3)
    def line(label, text, bold=False):
        nonlocal r
        ws.cell(row=r, column=2, value=label).font = Font(name=theme["font"], bold=True,
                                                          color=theme["dark"])
        c = ws.cell(row=r, column=3, value=text)
        c.font = Font(name=theme["font"], bold=bold)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    line("Purpose", purpose)
    r += 1
    for i, step in enumerate(how_to, 1):
        line(f"Step {i}", step)
    r += 1
    ws.cell(row=r, column=2, value="Colour key").font = Font(bold=True, color=theme["dark"])
    r += 1
    for lab, col, fc, txt in [("Input", theme["input"], "1F4E9E", "Type here (blue text, cream fill)"),
                              ("Formula", "FFFFFF", "000000", "Calculated: do not overwrite"),
                              ("Total", theme["mid"], theme["dark"], "Totals and subtotals")]:
        c = ws.cell(row=r, column=2, value=lab)
        c.fill, c.font, c.border = fill(col), Font(color=fc, bold=True), BORDER
        ws.cell(row=r, column=3, value=txt)
        r += 1
    if sheets:
        r += 1
        ws.cell(row=r, column=2, value="Sheets").font = Font(bold=True, color=theme["dark"])
        r += 1
        for name, desc in sheets:
            c = ws.cell(row=r, column=2, value=name)
            c.hyperlink = f"#'{name}'!A1"
            c.font = Font(color=theme["accent"], underline="single")
            ws.cell(row=r, column=3, value=desc)
            r += 1
    print_setup(ws, landscape=False)
    return ws


def finish_workbook(wb, path, active="README"):
    """Force Excel to recalc on open, pick the opening tab, save."""
    from openpyxl.workbook.properties import CalcProperties
    wb.calculation = CalcProperties(fullCalcOnLoad=True)
    if active in wb.sheetnames:
        wb.active = wb.sheetnames.index(active)
        for ws in wb.worksheets:
            ws.sheet_view.tabSelected = ws.title == active
    wb.save(path)
    return path
