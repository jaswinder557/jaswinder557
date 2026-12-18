#!/usr/bin/env python3
"""Example build: a themed monthly budget workbook with README, Inputs, Lists,
Transactions, Summary and Dashboard sheets. It shows every jas-excel-designer
convention; copy it as the starting point for a new build.

Usage: python3 example_budget_dashboard.py [out.xlsx] [--theme ocean]
"""
import random
import sys
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from xlsx_style import *  # noqa: E402,F401,F403

args = [a for a in sys.argv[1:] if not a.startswith("--")]
out = args[0] if args else "Budget_Dashboard_v1.0.xlsx"
theme_name = sys.argv[sys.argv.index("--theme") + 1] if "--theme" in sys.argv else "ocean"
T = THEMES[theme_name]
MONEY = "inr"
YEAR = 2027
CATS = ["Rent", "Groceries", "Utilities", "Transport", "Dining", "Health", "Shopping", "Savings"]
BUDGET = [25000, 12000, 4000, 5000, 6000, 3000, 7000, 15000]
MONTHS = [date(YEAR, m, 1) for m in range(1, 13)]

wb = new_workbook()
wb.remove(wb.active)

# ---- Lists (dropdown sources) ------------------------------------------------
ls = wb.create_sheet("Lists")
setup_sheet(ls, T, widths={"A": 18, "B": 18})
header_row(ls, 1, 1, ["Category", "Payment"], T)
for i, c in enumerate(CATS, 2):
    ls.cell(row=i, column=1, value=c)
for i, p in enumerate(["UPI", "Card", "Cash", "Bank transfer"], 2):
    ls.cell(row=i, column=2, value=p)
style_table(ls, 2, 1 + len(CATS), 1, 2, T, autofilter=False)
ls.sheet_state = "visible"

# ---- Inputs ------------------------------------------------------------------
inp = wb.create_sheet("Inputs")
setup_sheet(inp, T, widths={"A": 3, "B": 22, "C": 18, "D": 40})
r = title_block(inp, "Inputs", "Change cream cells only. Everything else updates.", T, width_cols=4)
section_label(inp, f"B{r}", "Settings", T)
r += 1
inp[f"B{r}"], inp[f"C{r}"], inp[f"D{r}"] = "Monthly income", 95000, "Take-home pay"
inp[f"B{r+1}"], inp[f"C{r+1}"], inp[f"D{r+1}"] = "Savings target %", 0.20, "Share of income"
inp[f"B{r+2}"], inp[f"C{r+2}"], inp[f"D{r+2}"] = "Year", YEAR, ""
style_table(inp, r, r + 2, 2, 4, T, formats={3: MONEY}, input_cols=[3], zebra=False,
            autofilter=False)
inp[f"C{r+1}"].number_format = FMT["pct"]
inp[f"C{r+2}"].number_format = "0"
name_range(wb, "Income", f"Inputs!$C${r}")
name_range(wb, "SavingsTarget", f"Inputs!$C${r+1}")
name_range(wb, "PlanYear", f"Inputs!$C${r+2}")
add_number_validation(inp, f"C{r}", 0)
add_number_validation(inp, f"C{r+1}", 0, 1)

r += 4
section_label(inp, f"B{r}", "Monthly budget by category", T)
r += 1
header_row(inp, r, 2, ["Category", "Budget / month", "Note"], T)
b0 = r + 1
for i, (c, b) in enumerate(zip(CATS, BUDGET)):
    inp.cell(row=b0 + i, column=2, value=f"=Lists!A{2+i}")
    inp.cell(row=b0 + i, column=3, value=b)
b1 = b0 + len(CATS) - 1
style_table(inp, b0, b1, 2, 4, T, formats={3: MONEY}, input_cols=[3, 4], autofilter=False)
total_row(inp, b1 + 1, 2, 4, T, sum_cols=[3], data_first=b0, data_last=b1, fmt=MONEY)
name_range(wb, "BudgetCats", f"Inputs!$B${b0}:$B${b1}")
name_range(wb, "BudgetAmt", f"Inputs!$C${b0}:$C${b1}")
inp.freeze_panes = "A4"

# ---- Transactions (raw data, one row per item) -----------------------------
tx = wb.create_sheet("Transactions")
setup_sheet(tx, T, widths={"A": 14, "B": 32, "C": 16, "D": 14, "E": 16, "F": 12})
header_row(tx, 1, 1, ["Date", "Description", "Category", "Payment", "Amount", "Month"], T)
random.seed(7)
rows = []
for m in range(1, 13):
    for c, b in zip(CATS, BUDGET):
        n = 1 if c in ("Rent", "Savings", "Utilities") else random.randint(2, 4)
        for _ in range(n):
            d = date(YEAR, m, random.randint(1, 28))
            amt = round(b / n * random.uniform(0.75, 1.25), -1)
            rows.append((d, f"{c} expense", c, random.choice(["UPI", "Card", "Cash"]), amt))
rows.sort()
for i, (d, desc, c, p, a) in enumerate(rows, 2):
    tx.cell(row=i, column=1, value=d)
    tx.cell(row=i, column=2, value=desc)
    tx.cell(row=i, column=3, value=c)
    tx.cell(row=i, column=4, value=p)
    tx.cell(row=i, column=5, value=a)
    tx.cell(row=i, column=6, value=f"=DATE(YEAR(A{i}),MONTH(A{i}),1)")
last = len(rows) + 1
style_table(tx, 2, last, 1, 6, T, formats={1: "date", 5: MONEY, 6: "month"},
            input_cols=[1, 2, 3, 4, 5])
TX_ROWS = 2000  # formulas look this far down, so new rows are picked up
add_list_validation(tx, f"C2:C{TX_ROWS}", f"=Lists!$A$2:$A${1+len(CATS)}")
add_list_validation(tx, f"D2:D{TX_ROWS}", "=Lists!$B$2:$B$5")
add_number_validation(tx, f"E2:E{TX_ROWS}", 0)
cf_data_bar(tx, f"E2:E{last}", T)
tx.freeze_panes = "A2"
print_setup(tx, landscape=False, repeat_rows="1:1")

# ---- Summary (category x month, all formulas) -------------------------------
sm = wb.create_sheet("Summary")
setup_sheet(sm, T, widths={"A": 16, **{chr(66 + i): 11 for i in range(15)}})
r = title_block(sm, "Spend by category and month", "Calculated from Transactions", T,
                width_cols=16)
hdr = r
header_row(sm, hdr, 1, ["Category"] + [m.strftime("%b") for m in MONTHS] +
           ["Total", "Budget/yr", "Variance"], T)
for j, m in enumerate(MONTHS):  # real dates in a hidden helper row for formulas
    c = sm.cell(row=hdr - 1, column=2 + j, value=f"=DATE(PlanYear,{m.month},1)")
    c.number_format = "mmm"
    c.font = Font(color="FFFFFF", size=6)
sm.row_dimensions[hdr - 1].hidden = True
s0 = hdr + 1
R = f"$2:${TX_ROWS}"
for i in range(len(CATS)):
    rr = s0 + i
    sm.cell(row=rr, column=1, value=f"=Lists!A{2+i}")
    for j in range(12):
        L = get_column_letter(2 + j)
        sm.cell(row=rr, column=2 + j,
                value=f"=SUMIFS(Transactions!$E$2:$E${TX_ROWS},"
                      f"Transactions!$C$2:$C${TX_ROWS},$A{rr},"
                      f"Transactions!$F$2:$F${TX_ROWS},{L}${hdr-1})")
    sm.cell(row=rr, column=14, value=f"=SUM(B{rr}:M{rr})")
    sm.cell(row=rr, column=15, value=f"=INDEX(BudgetAmt,MATCH($A{rr},BudgetCats,0))*12")
    sm.cell(row=rr, column=16, value=f"=O{rr}-N{rr}")
s1 = s0 + len(CATS) - 1
style_table(sm, s0, s1, 1, 16, T, formats={c: MONEY for c in range(2, 17)}, autofilter=False)
total_row(sm, s1 + 1, 1, 16, T, sum_cols=range(2, 17), data_first=s0, data_last=s1, fmt=MONEY)
cf_heatmap(sm, f"B{s0}:M{s1}", T, reverse=True)
cf_negative_red(sm, f"P{s0}:P{s1+1}", T)
sm.freeze_panes = sm.cell(row=s0, column=2)
print_setup(sm, repeat_rows=f"{hdr}:{hdr}")

# ---- Dashboard ----------------------------------------------------------------
db = wb.create_sheet("Dashboard")
setup_sheet(db, T, widths={"A": 2, **{get_column_letter(i): 12 for i in range(2, 18)}})
r = title_block(db, f"Budget Dashboard {YEAR}", "All amounts in INR  \u00b7  updates from Transactions",
                T, width_cols=17)
tot = f"Summary!$N${s1+1}"
kpi_tile(db, f"B{r}", "Total spend", f"={tot}", T, fmt=MONEY, width=3)
kpi_tile(db, f"F{r}", "Avg / month", f"={tot}/12", T, fmt=MONEY, width=3)
kpi_tile(db, f"J{r}", "Under / over budget", f"=Summary!$P${s1+1}", T, fmt=MONEY, width=3,
         color=T["good"])
kpi_tile(db, f"N{r}", "Savings rate", f"=IFERROR(Summary!$N${s0+7}/(Income*12),0)", T,
         fmt="pct", width=3, color=T["warn"])
# status line driven by formula
db.merge_cells(f"B{r+3}:Q{r+3}")
db[f"B{r+3}"] = (f'=IF(Summary!$P${s1+1}>=0,"\u2714 On track: under budget by "&TEXT(Summary!$P${s1+1},"#,##0"),'
                 f'"\u26a0 Over budget by "&TEXT(-Summary!$P${s1+1},"#,##0"))')
db[f"B{r+3}"].font = Font(bold=True, color=T["dark"], size=11)
db[f"B{r+3}"].alignment = Alignment(horizontal="center")

# helper data for charts (visible, small, labelled)
h = r + 22
section_label(db, f"B{h-1}", "Chart data (formulas)", T)
header_row(db, h, 2, ["Month", "Spend", "Budget"], T)
for j in range(12):
    L = get_column_letter(2 + j)
    db.cell(row=h + 1 + j, column=2, value=MONTHS[j].strftime("%b"))
    db.cell(row=h + 1 + j, column=3, value=f"=Summary!{L}{s1+1}")
    db.cell(row=h + 1 + j, column=4, value=f"=Inputs!$C${b1+1}")
style_table(db, h + 1, h + 12, 2, 4, T, formats={3: MONEY, 4: MONEY}, autofilter=False)
header_row(db, h, 7, ["Category", "Total"], T)
for i in range(len(CATS)):
    db.cell(row=h + 1 + i, column=7, value=f"=Summary!A{s0+i}")
    db.cell(row=h + 1 + i, column=8, value=f"=Summary!N{s0+i}")
style_table(db, h + 1, h + len(CATS), 7, 8, T, formats={8: MONEY}, autofilter=False)

line_chart(db, f"B{r+5}", db, (2, h + 1, 2, h + 12), (3, h, 4, h + 12),
           "Monthly spend vs budget", T, width=17, height=8)
donut_chart(db, f"K{r+5}", db, (7, h + 1, 7, h + len(CATS)), (8, h, 8, h + len(CATS)),
            "Where the money goes", T, width=13, height=8)
print_setup(db, area=f"A1:Q{r+21}")

# ---- README first, then save ------------------------------------------------
readme_sheet(wb, f"Budget Dashboard {YEAR}",
             "Track spending against a monthly budget and see it on one dashboard.",
             ["Set income, savings target and category budgets on Inputs (cream cells).",
              "Add each expense as a new row on Transactions; use the dropdowns.",
              "Summary and Dashboard update by themselves. Don't type over formulas."],
             T, version="v1.0", date=date.today().isoformat(),
             sheets=[("Dashboard", "KPIs and charts"), ("Inputs", "Income and budgets"),
                     ("Transactions", "One row per expense"),
                     ("Summary", "Category x month totals"), ("Lists", "Dropdown values")])
wb.move_sheet("Dashboard", offset=-(wb.sheetnames.index("Dashboard") - 1))
finish_workbook(wb, out, active="Dashboard")
print(f"Saved {out} with theme '{theme_name}'")
