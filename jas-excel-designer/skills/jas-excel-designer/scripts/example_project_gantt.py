#!/usr/bin/env python3
"""Example build: project plan with a Gantt-style weekly timeline drawn by
conditional formatting, status pills, overdue highlighting and a progress summary.

Usage: python3 example_project_gantt.py [out.xlsx] [--theme midnight]
"""
import sys
from datetime import date, timedelta
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from xlsx_style import *  # noqa: E402,F401,F403

args = [a for a in sys.argv[1:] if not a.startswith("--")]
out = args[0] if args else "Project_Plan_v1.0.xlsx"
theme_name = sys.argv[sys.argv.index("--theme") + 1] if "--theme" in sys.argv else "midnight"
T = THEMES[theme_name]
F = T["font"]
START = date(2027, 1, 4)  # a Monday
WEEKS = 16
STATUSES = ["Not started", "In progress", "Done", "Blocked"]
TASKS = [  # phase, task, owner, start offset days, duration days, % done, status
    ("Plan", "Kick-off and scope", "Jas", 0, 5, 1.0, "Done"),
    ("Plan", "Requirements and PRD", "Asha", 5, 10, 1.0, "Done"),
    ("Design", "Wireframes", "Ravi", 12, 10, 0.8, "In progress"),
    ("Design", "Visual design", "Ravi", 19, 12, 0.3, "In progress"),
    ("Build", "Backend APIs", "Neha", 21, 25, 0.2, "In progress"),
    ("Build", "Mobile app", "Karan", 28, 30, 0.0, "Not started"),
    ("Build", "Payments integration", "Neha", 42, 10, 0.0, "Blocked"),
    ("Test", "QA and bug fixing", "Asha", 56, 20, 0.0, "Not started"),
    ("Launch", "App Store submission", "Jas", 77, 5, 0.0, "Not started"),
    ("Launch", "Go-live and marketing", "Jas", 84, 10, 0.0, "Not started"),
]

wb = new_workbook()
ws = wb.active
ws.title = "Plan"
widths = {"A": 2, "B": 5, "C": 10, "D": 26, "E": 14, "F": 12, "G": 12, "H": 7, "I": 9, "J": 13}
setup_sheet(ws, T, widths=widths, zoom=90)
first_wk_col = 12  # column L
for k in range(WEEKS):
    ws.column_dimensions[get_column_letter(first_wk_col + k)].width = 4.2
ws.column_dimensions["K"].width = 2
last_col = first_wk_col + WEEKS - 1
r = title_block(ws, "Project Plan: App Launch", "Week columns fill in from Start and End. "
                "Change dates, % done and status in cream cells.", T, width_cols=last_col)

# inputs: project start and "today" (TODAY() by default; type a date to freeze it)
ws[f"D{r}"] = "Project start (week 1)"
ws[f"D{r}"].font = Font(name=F, bold=True, color=T["dark"])
ws[f"E{r}"] = START
ws[f"D{r+1}"] = "Status date"
ws[f"D{r+1}"].font = Font(name=F, bold=True, color=T["dark"])
ws[f"E{r+1}"] = "=TODAY()"
for c in (f"E{r}", f"E{r+1}"):
    ws.merge_cells(f"{c}:{'F' + c[1:]}")
    ws[c].number_format = FMT["date"]
    ws[c].fill = fill(T["input"])
    ws[c].font = Font(name=F, color="1F4E9E")
name_range(wb, "ProjStart", f"Plan!$E${r}")
name_range(wb, "AsOf", f"Plan!$E${r+1}")

h = r + 3
header_row(ws, h, 2, ["ID", "Phase", "Task", "Owner", "Start", "End", "Days",
                      "% done", "Status"], T)
for k in range(WEEKS):  # week header dates
    c = ws.cell(row=h, column=first_wk_col + k, value=f"=ProjStart+{7*k}")
    c.number_format = "dd mmm"
    c.font = Font(name=F, size=7, bold=True, color="FFFFFF")
    c.fill = fill(T["primary"])
    c.alignment = Alignment(text_rotation=90, horizontal="center")
ws.row_dimensions[h].height = 42
d0 = h + 1
for i, (ph, task, own, off, dur, pct, st) in enumerate(TASKS):
    rr = d0 + i
    vals = [i + 1, ph, task, own, START + timedelta(days=off),
            START + timedelta(days=off + dur - 1), f"=NETWORKDAYS(F{rr},G{rr})", pct, st]
    for j, v in enumerate(vals):
        ws.cell(row=rr, column=2 + j, value=v)
    for k in range(WEEKS):
        ws.cell(row=rr, column=first_wk_col + k).border = Border(
            left=Side(style="hair", color="E0E0E0"), bottom=Side(style="hair", color="E0E0E0"))
d1 = d0 + len(TASKS) - 1
style_table(ws, d0, d1, 2, 10, T, formats={6: "date", 7: "date", 9: "0%"},
            input_cols=[3, 4, 5, 6, 7, 9, 10], autofilter=False)
ws.auto_filter.ref = f"B{h}:J{d1}"
add_list_validation(ws, f"J{d0}:J{d1+40}", STATUSES)
add_number_validation(ws, f"I{d0}:I{d1+40}", 0, 1)
cf_status(ws, f"J{d0}:J{d1}", {"Done": "good", "In progress": T["accent"],
                               "Blocked": "bad", "Not started": "9E9E9E"}, T)
cf_data_bar(ws, f"I{d0}:I{d1}", T)

# Gantt: done part dark, remaining part accent, today's week outlined
L0, L1 = get_column_letter(first_wk_col), get_column_letter(last_col)
grid = f"{L0}{d0}:{L1}{d1}"
wk = f"{L0}${h}"
done_rule = f"AND({wk}+6>=$F{d0},{wk}<=$F{d0}+($G{d0}-$F{d0})*$I{d0})"
plan_rule = f"AND({wk}+6>=$F{d0},{wk}<=$G{d0})"
ws.conditional_formatting.add(grid, FormulaRule(formula=[done_rule], fill=fill(T["primary"]),
                                                stopIfTrue=True))
ws.conditional_formatting.add(grid, FormulaRule(formula=[plan_rule], fill=fill(T["accent"])))
ws.conditional_formatting.add(f"{L0}{h}:{L1}{d1}", FormulaRule(
    formula=[f"AND(AsOf>={wk},AsOf<{wk}+7)"],
    border=Border(left=Side(style="medium", color=T["bad"]),
                  right=Side(style="medium", color=T["bad"]))))
# overdue: end passed and not done -> red bold task name
cf_row_highlight(ws, f"D{d0}:D{d1}", f'AND($G{d0}<AsOf,$J{d0}<>"Done")', T, key="bad")
ws.freeze_panes = ws.cell(row=d0, column=5)

# Summary block under the plan
s = d1 + 2
section_label(ws, f"D{s}", "Progress summary", T)
header_row(ws, s + 1, 4, ["Measure", "Value"], T)
summary = [
    ("Tasks", f"=COUNTA(D{d0}:D{d1})", "int"),
    ("Done", f'=COUNTIF(J{d0}:J{d1},"Done")', "int"),
    ("Blocked", f'=COUNTIF(J{d0}:J{d1},"Blocked")', "int"),
    ("Overdue", f'=SUMPRODUCT((G{d0}:G{d1}<AsOf)*(J{d0}:J{d1}<>"Done"))', "int"),
    ("Work done (by days)", f"=IFERROR(SUMPRODUCT(H{d0}:H{d1},I{d0}:I{d1})/SUM(H{d0}:H{d1}),0)", "pct"),
    ("Finish date", f"=MAX(G{d0}:G{d1})", "date"),
    ("Health", f'=IF(E{s+4}>0,"\u26a0 Blocked work",IF(E{s+5}>0,"\u25bc Behind","\u2714 On track"))', None),
]
for k, (m, fml, fm) in enumerate(summary):
    rr = s + 2 + k
    ws.cell(row=rr, column=4, value=m)
    ws.cell(row=rr, column=5, value=fml)
style_table(ws, s + 2, s + 1 + len(summary), 4, 5, T, autofilter=False)
for k, (_, _, fm) in enumerate(summary):
    if fm:
        ws.cell(row=s + 2 + k, column=5).number_format = FMT.get(fm, fm)
cf_status(ws, f"E{s+8}", {"\u26a0 Blocked work": "bad", "\u25bc Behind": "warn",
                          "\u2714 On track": "good"}, T)
bar_chart(ws, f"G{s}", ws, (4, d0, 4, d1), (9, h, 9, d1), "% done by task", T,
          horizontal=True, width=14, height=7, y_max=1, y_fmt="0%")
print_setup(ws, repeat_rows=f"{h}:{h}")

readme_sheet(wb, "Project Plan: App Launch",
             "Plan tasks, see them on a weekly timeline, and track progress and risks.",
             ["Set the project start (a Monday) and edit tasks, owners and dates.",
              "Update % done and pick a status; the bars fill dark as work is done.",
              "The red outline marks this week; overdue task names turn red."],
             T, version="v1.0", date=date.today().isoformat(),
             sheets=[("Plan", "Tasks, Gantt timeline and summary")])
finish_workbook(wb, out, active="Plan")
print(f"Saved {out} with theme '{theme_name}'")
