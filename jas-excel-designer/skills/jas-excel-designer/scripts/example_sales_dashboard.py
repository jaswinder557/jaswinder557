#!/usr/bin/env python3
"""Example build: sales dashboard with order data, monthly targets, region and
product rollups, a top-5 customer list (works in every Excel version) and charts.

Usage: python3 example_sales_dashboard.py [out.xlsx] [--theme emerald]
"""
import random
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from xlsx_style import *  # noqa: E402,F401,F403

args = [a for a in sys.argv[1:] if not a.startswith("--")]
out = args[0] if args else "Sales_Dashboard_v1.0.xlsx"
theme_name = sys.argv[sys.argv.index("--theme") + 1] if "--theme" in sys.argv else "emerald"
T = THEMES[theme_name]
F = T["font"]
MONEY = "inr"
YEAR = 2027
MONTHS = [date(YEAR, m, 1) for m in range(1, 13)]
REGIONS = ["North", "South", "East", "West"]
PRODUCTS = [("Basic plan", 4999), ("Pro plan", 12999), ("Enterprise", 49999),
            ("Setup service", 15000), ("Training", 8000)]
CUSTOMERS = ["Apex Traders", "Bluebird Foods", "Cedar Clinics", "Delta Logistics",
             "Evergreen Schools", "Falcon Retail", "Globe Pharma", "Harbor Hotels",
             "Indus Textiles", "Jade Interiors", "Kite Motors", "Lotus Spa"]
REPS = ["Aman", "Bhavna", "Chirag", "Divya"]
N = 3000  # rows the formulas cover

wb = new_workbook()
wb.remove(wb.active)

# ---- Lists -------------------------------------------------------------------
ls = wb.create_sheet("Lists")
setup_sheet(ls, T, widths={"A": 14, "B": 18, "C": 12, "D": 22, "E": 10})
header_row(ls, 1, 1, ["Region", "Product", "List price", "Customer", "Rep"], T)
for i, v in enumerate(REGIONS, 2):
    ls.cell(row=i, column=1, value=v)
for i, (p, pr) in enumerate(PRODUCTS, 2):
    ls.cell(row=i, column=2, value=p)
    ls.cell(row=i, column=3, value=pr).number_format = FMT[MONEY]
for i, v in enumerate(CUSTOMERS, 2):
    ls.cell(row=i, column=4, value=v)
for i, v in enumerate(REPS, 2):
    ls.cell(row=i, column=5, value=v)
P_END, C_END = 1 + len(PRODUCTS), 1 + len(CUSTOMERS)
name_range(wb, "Products", f"Lists!$B$2:$B${P_END}")
name_range(wb, "Prices", f"Lists!$C$2:$C${P_END}")

# ---- Targets (inputs) --------------------------------------------------------
tg = wb.create_sheet("Targets")
setup_sheet(tg, T, widths={"A": 3, "B": 12, "C": 16})
r = title_block(tg, "Monthly targets", "Cream cells are inputs", T, width_cols=3)
header_row(tg, r, 2, ["Month", "Target"], T)
t0 = r + 1
for j, m in enumerate(MONTHS):
    tg.cell(row=t0 + j, column=2, value=m)
    tg.cell(row=t0 + j, column=3, value=900000 + 40000 * j)
style_table(tg, t0, t0 + 11, 2, 3, T, formats={2: "month", 3: MONEY}, input_cols=[3],
            autofilter=False)
total_row(tg, t0 + 12, 2, 3, T, sum_cols=[3], data_first=t0, data_last=t0 + 11, fmt=MONEY)
name_range(wb, "TargetMonths", f"Targets!$B${t0}:$B${t0+11}")
name_range(wb, "TargetAmt", f"Targets!$C${t0}:$C${t0+11}")

# ---- Orders (data) -------------------------------------------------------------
od = wb.create_sheet("Orders")
cols = ["Date", "Invoice", "Customer", "Region", "Product", "Qty", "Unit price",
        "Discount %", "Revenue", "Rep", "Month"]
setup_sheet(od, T, widths=dict(zip("ABCDEFGHIJK", [12, 12, 20, 10, 16, 6, 12, 10, 14, 10, 9])))
header_row(od, 1, 1, cols, T)
random.seed(11)
cust_region = {c: REGIONS[i % 4] for i, c in enumerate(CUSTOMERS)}
weights = [random.uniform(0.3, 3) for _ in CUSTOMERS]
orders = []
for m in range(1, 13):
    for _ in range(random.randint(14, 22)):
        c = random.choices(CUSTOMERS, weights)[0]
        p = random.choices([x[0] for x in PRODUCTS], [5, 4, 1, 2, 2])[0]
        orders.append((date(YEAR, m, random.randint(1, 28)), c, p, random.randint(1, 8),
                       random.choice([0, 0, 0, 0.05, 0.1])))
orders.sort()
for i, (d, c, p, q, disc) in enumerate(orders, 2):
    od.cell(row=i, column=1, value=d)
    od.cell(row=i, column=2, value=f"INV-{1000+i-1}")
    od.cell(row=i, column=3, value=c)
    od.cell(row=i, column=4, value=cust_region[c])
    od.cell(row=i, column=5, value=p)
    od.cell(row=i, column=6, value=q)
    od.cell(row=i, column=7, value=f"=IFERROR(INDEX(Prices,MATCH(E{i},Products,0)),0)")
    od.cell(row=i, column=8, value=disc)
    od.cell(row=i, column=9, value=f"=F{i}*G{i}*(1-H{i})")
    od.cell(row=i, column=10, value=REPS[CUSTOMERS.index(c) % 4])
    od.cell(row=i, column=11, value=f"=DATE(YEAR(A{i}),MONTH(A{i}),1)")
last = len(orders) + 1
style_table(od, 2, last, 1, 11, T,
            formats={1: "date", 7: MONEY, 8: "0%", 9: MONEY, 11: "month"},
            input_cols=[1, 2, 3, 4, 5, 6, 8, 10])
add_list_validation(od, f"C2:C{N}", f"=Lists!$D$2:$D${C_END}")
add_list_validation(od, f"D2:D{N}", f"=Lists!$A$2:$A${1+len(REGIONS)}")
add_list_validation(od, f"E2:E{N}", f"=Lists!$B$2:$B${P_END}")
add_list_validation(od, f"J2:J{N}", f"=Lists!$E$2:$E${1+len(REPS)}")
add_number_validation(od, f"H2:H{N}", 0, 0.5)
cf_data_bar(od, f"I2:I{last}", T)
od.freeze_panes = "A2"


def rng(col):
    return f"Orders!${col}$2:${col}${N}"


# ---- Calc --------------------------------------------------------------------
cl = wb.create_sheet("Calc")
setup_sheet(cl, T, widths={"A": 3, "B": 20, **{get_column_letter(c): 13 for c in range(3, 10)}})
r = title_block(cl, "Calculations", "Formulas only: feeds the Dashboard", T, width_cols=9)
# 1. Month x region
section_label(cl, f"B{r}", "Revenue by month and region", T)
h1 = r + 1
header_row(cl, h1, 2, ["Month"] + REGIONS + ["Total", "Target", "% of target"], T)
m0 = h1 + 1
for j, m in enumerate(MONTHS):
    rr = m0 + j
    cl.cell(row=rr, column=2, value=m)
    for k in range(len(REGIONS)):
        rl = get_column_letter(3 + k)
        cl.cell(row=rr, column=3 + k,
                value=f"=SUMIFS({rng('I')},{rng('K')},$B{rr},{rng('D')},{rl}${h1})")
    cl.cell(row=rr, column=7, value=f"=SUM(C{rr}:F{rr})")
    cl.cell(row=rr, column=8, value=f"=IFERROR(INDEX(TargetAmt,MATCH($B{rr},TargetMonths,0)),0)")
    cl.cell(row=rr, column=9, value=f"=IFERROR(G{rr}/H{rr},0)")
m1 = m0 + 11
style_table(cl, m0, m1, 2, 9, T, formats={2: "month", **{c: MONEY for c in range(3, 9)}, 9: "pct"},
            autofilter=False)
total_row(cl, m1 + 1, 2, 9, T, sum_cols=range(3, 9), data_first=m0, data_last=m1, fmt=MONEY)
cl.cell(row=m1 + 1, column=9, value=f"=IFERROR(G{m1+1}/H{m1+1},0)").number_format = FMT["pct"]
cf_heatmap(cl, f"C{m0}:F{m1}", T)
cf_traffic_icons(cl, f"I{m0}:I{m1}")

# 2. Product mix
p_h = m1 + 4
section_label(cl, f"B{p_h-1}", "Revenue by product", T)
header_row(cl, p_h, 2, ["Product", "Revenue", "Units", "Share"], T)
p0 = p_h + 1
for i in range(len(PRODUCTS)):
    rr = p0 + i
    cl.cell(row=rr, column=2, value=f"=Lists!B{2+i}")
    cl.cell(row=rr, column=3, value=f"=SUMIFS({rng('I')},{rng('E')},$B{rr})")
    cl.cell(row=rr, column=4, value=f"=SUMIFS({rng('F')},{rng('E')},$B{rr})")
    cl.cell(row=rr, column=5, value=f"=IFERROR(C{rr}/SUM($C${p0}:$C${p0+len(PRODUCTS)-1}),0)")
p1 = p0 + len(PRODUCTS) - 1
style_table(cl, p0, p1, 2, 5, T, formats={3: MONEY, 4: "int", 5: "pct"}, autofilter=False)

# 3. Customer totals with a tiny tie-break so LARGE + MATCH finds each one once
c_h = p1 + 3
section_label(cl, f"B{c_h-1}", "Revenue by customer", T)
header_row(cl, c_h, 2, ["Customer", "Revenue", "Orders", "Rank key"], T)
c0 = c_h + 1
for i in range(len(CUSTOMERS)):
    rr = c0 + i
    cl.cell(row=rr, column=2, value=f"=Lists!D{2+i}")
    cl.cell(row=rr, column=3, value=f"=SUMIFS({rng('I')},{rng('C')},$B{rr})")
    cl.cell(row=rr, column=4, value=f"=COUNTIF({rng('C')},$B{rr})")
    cl.cell(row=rr, column=5, value=f"=C{rr}+ROW()/1000000")
c1 = c0 + len(CUSTOMERS) - 1
style_table(cl, c0, c1, 2, 5, T, formats={3: MONEY, 4: "int", 5: "0.000000"}, autofilter=False)

# ---- Dashboard ---------------------------------------------------------------
db = wb.create_sheet("Dashboard")
setup_sheet(db, T, widths={"A": 2, **{get_column_letter(i): 11.5 for i in range(2, 19)}})
r = title_block(db, f"Sales Dashboard {YEAR}", "All amounts in INR  \u00b7  updates from Orders",
                T, width_cols=18)
TOT = f"Calc!$G${m1+1}"
kpi_tile(db, f"B{r}", "Revenue", f"={TOT}", T, fmt=MONEY, width=3)
kpi_tile(db, f"F{r}", "Orders", f"=COUNTA({rng('B')})", T, fmt="int", width=3)
kpi_tile(db, f"J{r}", "Avg order value", f"=IFERROR({TOT}/COUNTA({rng('B')}),0)", T,
         fmt=MONEY, width=3)
kpi_tile(db, f"N{r}", "% of target", f"=Calc!$I${m1+1}", T, fmt="pct", width=3,
         color=T["warn"])
db.merge_cells(f"B{r+3}:R{r+3}")
db[f"B{r+3}"] = (f'=IF(Calc!$I${m1+1}>=1,"\u25b2 Ahead of target by "&TEXT(Calc!$I${m1+1}-1,"0.0%"),'
                 f'"\u25bc Behind target by "&TEXT(1-Calc!$I${m1+1},"0.0%"))'
                 f'&"   \u00b7   Best region: "&INDEX(Calc!$C${h1}:$F${h1},'
                 f'MATCH(MAX(Calc!$C${m1+1}:$F${m1+1}),Calc!$C${m1+1}:$F${m1+1},0))')
db[f"B{r+3}"].font = Font(name=F, bold=True, size=11, color=T["dark"])
db[f"B{r+3}"].alignment = Alignment(horizontal="center")

bar = bar_chart(db, f"B{r+5}", cl, (2, m0, 2, m1), (3, h1, 6, m1),
                "Monthly revenue by region vs target", T, stacked=True, width=18, height=8,
                y_fmt=MONEY)
bar.x_axis.number_format = "mmm"
tl = LineChart()  # target as a dashed line on the same axes
tl.add_data(Reference(cl, min_col=8, min_row=h1, max_row=m1), titles_from_data=True)
tl.series[0].graphicalProperties.line.solidFill = T["bad"]
tl.series[0].graphicalProperties.line.dashStyle = "dash"
tl.series[0].graphicalProperties.line.width = 22000
bar += tl
donut_chart(db, f"M{r+5}", cl, (2, p0, 2, p1), (3, p_h, 3, p1), "Product mix", T,
            width=12, height=8)

# Top 5 customers table
t_r = r + 22
section_label(db, f"B{t_r}", "Top 5 customers", T)
header_row(db, t_r + 1, 2, ["#", "Customer", "", "Revenue", "Orders"], T)
db.merge_cells(start_row=t_r + 1, start_column=3, end_row=t_r + 1, end_column=4)
for k in range(5):
    rr = t_r + 2 + k
    key = f"LARGE(Calc!$E${c0}:$E${c1},$B{rr})"
    pos = f"MATCH({key},Calc!$E${c0}:$E${c1},0)"
    db.cell(row=rr, column=2, value=f"=ROW()-{t_r+1}")
    db.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=4)
    db.cell(row=rr, column=3, value=f"=INDEX(Calc!$B${c0}:$B${c1},{pos})")
    db.cell(row=rr, column=5, value=f"=INDEX(Calc!$C${c0}:$C${c1},{pos})")
    db.cell(row=rr, column=6, value=f"=INDEX(Calc!$D${c0}:$D${c1},{pos})")
style_table(db, t_r + 2, t_r + 6, 2, 6, T, formats={5: MONEY, 6: "int"}, autofilter=False)
cf_data_bar(db, f"E{t_r+2}:E{t_r+6}", T)
# Region table next to it
section_label(db, f"I{t_r}", "Regions", T)
header_row(db, t_r + 1, 9, ["Region", "Revenue", "Share"], T)
for k, reg in enumerate(REGIONS):
    rr = t_r + 2 + k
    col = get_column_letter(3 + k)
    db.cell(row=rr, column=9, value=f"=Calc!{col}{h1}")
    db.cell(row=rr, column=10, value=f"=Calc!{col}{m1+1}")
    db.cell(row=rr, column=11, value=f"=IFERROR(J{rr}/{TOT},0)")
style_table(db, t_r + 2, t_r + 5, 9, 11, T, formats={10: MONEY, 11: "pct"}, autofilter=False)
cf_two_color(db, f"K{t_r+2}:K{t_r+5}", T)
print_setup(db, area=f"A1:R{t_r+7}")

readme_sheet(wb, f"Sales Dashboard {YEAR}",
             "Track orders against monthly targets by region, product and customer.",
             ["Set monthly targets on Targets and prices on Lists (cream cells).",
              "Add each order as a new row on Orders; price fills in from the product.",
              "Calc and Dashboard update by themselves. Don't type over formulas."],
             T, version="v1.0", date=date.today().isoformat(),
             sheets=[("Dashboard", "KPIs, charts, top customers"), ("Orders", "One row per order"),
                     ("Targets", "Monthly targets"), ("Calc", "Rollups behind the dashboard"),
                     ("Lists", "Regions, products and prices, customers, reps")])
wb.move_sheet("Dashboard", offset=-(wb.sheetnames.index("Dashboard") - 1))
finish_workbook(wb, out, active="Dashboard")
print(f"Saved {out} with theme '{theme_name}'")
