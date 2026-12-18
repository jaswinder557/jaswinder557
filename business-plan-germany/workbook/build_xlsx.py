"""Build the Germany IT services business plan workbook (v1.2 plan) with live formulas."""
import math, sys, json, datetime
sys.path.insert(0, "/root/.claude/plugins/synced/f18b9aa7-d680-4870-a082-bc39eb23493a_8d08a548-2823-42b5-995b-c8eb04cf4477/jas-excel-designer/skills/jas-excel-designer/scripts")
from xlsx_style import *
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.formatting.rule import FormulaRule, CellIsRule

OUT = sys.argv[1]
T = THEMES["corporate"]
F = T["font"]
EUR = "€#,##0;[Red]-€#,##0"
EURK = '€#,##0,"k";[Red]-€#,##0,"k"'
PCT = "0.0%"
cfg = json.load(open("/home/user/jaswinder557/business-plan-germany/model/v12_base.json"))

wb = new_workbook()
wb.remove(wb.active)
names = {}

def nm(name, ref):
    name_range(wb, name, ref)

def cell(ws, ref, v, fmt=None, bold=False, color=None, inp=False, wrap=False, size=10, align=None, italic=False):
    c = ws[ref]
    c.value = v
    c.font = Font(name=F, size=size, bold=bold, italic=italic,
                  color=("1F4E9E" if inp else (color or "000000")))
    if inp:
        c.fill = fill(T["input"])
        c.border = BORDER
    if fmt:
        c.number_format = FMT.get(fmt, fmt)
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, vertical="top", horizontal=align)
    return c

INR_CR = '₹#,##0.00" Cr";[Red]-₹#,##0.00" Cr"'
INR_L = '₹#,##0.0" L";[Red]-₹#,##0.0" L"'
INR_FULL = '[>=10000000]₹##\\,##\\,##\\,##0;[>=100000]₹##\\,##\\,##0;₹#,##0'
from copy import copy as _copy
def mirror_inr(ws, r0, r1, c0, c1, dr0, dc0, scale=1e7, fmt=None, money=None):
    """Copy a block as formulas; money cells (euro formats) become EUR x InpFX / scale."""
    fmt = fmt or INR_CR
    money = money or {EUR, EURK, '€#,##0.00,,"M";[Red]-€#,##0.00,,"M"'}
    for r in range(r0, r1 + 1):
        for c in range(c0, c1 + 1):
            src = ws.cell(row=r, column=c)
            dst = ws.cell(row=dr0 + r - r0, column=dc0 + c - c0)
            dst.font, dst.fill, dst.border, dst.alignment = _copy(src.font), _copy(src.fill), _copy(src.border), _copy(src.alignment)
            v = src.value
            if v is None:
                continue
            ref = f"{CL(c)}{r}"
            if src.number_format in money:
                dst.value = f"={ref}*InpFX/{int(scale)}"
                dst.number_format = fmt
            elif isinstance(v, str) and not v.startswith("="):
                dst.value = v
            else:
                dst.value = f"={ref}"
                dst.number_format = src.number_format
        ws.row_dimensions[dr0 + r - r0].height = ws.row_dimensions[r].height

def lines_for(text, width):
    if text is None or (isinstance(text, str) and text.startswith("=")):
        return 1
    s = str(text)
    return max(1, sum(math.ceil(max(1, len(part)) / max(1.0, width * 1.05)) for part in s.split("\n")))

# ===========================================================================
# Lists
# ===========================================================================
LISTS = {
    "Scenario": ["Base", "Upside", "Downside"],
    "YesNo": ["Yes", "No"],
    "RoleType": ["Billable", "Delivery lead (COGS)", "Overhead"],
    "RevLine": ["SAP data", "Embedded", "Partner consultants", "Onsite Blue Card", "None"],
    "Status": ["Not started", "In progress", "Done", "Blocked"],
    "HML": ["H", "M", "L"],
    "Result": ["Pass", "Watch", "Fail"],
}
REV_LINES = LISTS["RevLine"][:4]

# ===========================================================================
# Inputs
# ===========================================================================
inp = wb.create_sheet("Inputs")
setup_sheet(inp, T, widths={"A": 3, "B": 44, "C": 16, "D": 16, "E": 16, "F": 54})
title_block(inp, "Inputs and assumptions", "Every number the model uses is typed once, here or on Roles and Hiring. Cream cells are inputs.", T, width_cols=6)
r = 4
section_label(inp, f"B{r}", "General", T); r += 1
GEN = [
    ("InpStart", "Plan start date", datetime.date(2027, 1, 1), "date", "Month 1 of the model"),
    ("InpHours", "Billable hours per person per month", 160, "int", "Capacity before utilization"),
    ("InpDemandRamp", "Demand ramp-up (months)", 6, "int", "Founding team reaches full demand linearly"),
    ("InpNewHireRamp", "New-hire ramp-up (months)", 2, "int", "Each later hire reaches full billing linearly"),
    ("InpRateGrowth", "Rate increase per year", 0.03, PCT, "Applied from year 2"),
    ("InpSalaryGrowth", "Salary increase per year", 0.07, PCT, "Delhi salary inflation"),
    ("InpOpeningCash", "Opening cash (share capital + founders)", 100000, EUR, "€25k share capital + €75k founders"),
    ("InpDSO", "Days sales outstanding (DSO)", 45, "int", "Receivables held at this many days of revenue"),
    ("InpTax", "Tax rate on positive EBITDA", 0.30, PCT, "Corporate + trade tax; no loss carry-forward (simplification)"),
    ("InpFX", "Exchange rate (₹ per €)", 100, "int", "Drives every ₹ figure in the workbook (L = lakh, Cr = crore). Update at launch"),
]
def put_inputs(rows, r):
    header_row(inp, r, 2, ["Input", "Value", "In ₹", "", "Note"], T); r += 1
    for name, label, val, fmt, note in rows:
        cell(inp, f"B{r}", label)
        cell(inp, f"C{r}", val, fmt=fmt, inp=True)
        if fmt == EUR:
            cell(inp, f"D{r}", f"=C{r}*InpFX", fmt=INR_FULL)
        cell(inp, f"F{r}", note, color="595959", italic=True)
        nm(name, f"Inputs!$C${r}")
        r += 1
    return r + 1
r = put_inputs(GEN, r)
section_label(inp, f"B{r}", "Overheads (per month)", T); r += 1
r = put_inputs([
    ("InpRent", "Rent: Delhi running costs + Frankfurt virtual office", 1200, EUR, "Jaswinder's Delhi office from day one"),
    ("InpTools", "Tools and licences per head", 80, EUR, "HubSpot, M365, Jira, laptops"),
    ("InpAdmin", "Admin, legal, tax, insurance, travel", 4500, EUR, "Steuerberater, CA, insurance, travel"),
    ("InpMktFixed", "Marketing, fixed", 2000, EUR, "Website, events, ads"),
    ("InpMktPct", "Marketing, share of revenue", 0.02, PCT, ""),
    ("InpCommission", "Sales commission, share of revenue", 0.01, PCT, ""),
], r)
section_label(inp, f"B{r}", "Sales funnel", T); r += 1
r = put_inputs([
    ("InpDeal", "Average first deal size", 120000, EUR, ""),
    ("InpWin", "Win rate (opportunity to deal)", 0.25, PCT, ""),
    ("InpLeadOpp", "Lead to opportunity", 0.20, PCT, ""),
    ("InpRepeat", "Share of revenue from existing clients", 0.60, PCT, "Pods, retainers, long assignments"),
], r)
section_label(inp, f"B{r}", "Funding", T); r += 1
r = put_inputs([
    ("InpFactoring", "Factoring line available", 500000, EUR, "Costs about 1.5–3% of invoices factored, only when used"),
    ("InpReserveMonths", "Reserve rule: months of operating costs", 3, "int", "Funding need = lowest cash + this many months of opex"),
], r)
cell(inp, f"B{r-1}", "Factoring line signed?")
cell(inp, f"C{r-1}", "No", inp=True)
cell(inp, f"F{r-1}", "Set to Yes once the factoring contract is signed (drives the scorecard)", color="595959", italic=True)
nm("InpFactoringSigned", f"Inputs!$C${r-1}")
add_list_validation(inp, f"C{r-1}", "=Lists!$C$2:$C$3")
r += 1
section_label(inp, f"B{r}", "Funding events (cash in)", T); r += 1
header_row(inp, r, 2, ["Source", "Month", "Amount (€)", "In ₹", "Note"], T); r += 1
f0 = r
cell(inp, f"B{r}", "KfW start-up loan", inp=True); cell(inp, f"C{r}", 3, inp=True, fmt="int")
cell(inp, f"D{r}", 100000, inp=True, fmt=EUR); cell(inp, f"F{r}", "Bank to confirm", color="595959", italic=True)
for rr in range(r + 1, r + 5):
    for col in "BCD":
        cell(inp, f"{col}{rr}", None, inp=True, fmt=(EUR if col == "D" else None))
for rr in range(f0, f0 + 5):
    cell(inp, f"E{rr}", f'=IF(D{rr}="","",D{rr}*InpFX)', fmt=INR_FULL)
nm("Fund_Month", f"Inputs!$C${f0}:$C${f0+4}")
nm("Fund_Amt", f"Inputs!$D${f0}:$D${f0+4}")
r = f0 + 6
section_label(inp, f"B{r}", "Scenario levers", T); r += 1
header_row(inp, r, 2, ["Lever", "Base", "Upside", "Downside", "What it does"], T)
nm("ScnNames", f"Inputs!$C${r}:$E${r}")
r += 1
LEV = [
    ("Lev_Util", "Utilization change (points)", 0, 0, -0.10, "+0.0%;-0.0%;0.0%", "Added to every role whose shock flag is Yes (partners stay at 100%)"),
    ("Lev_Rate", "Rate multiplier", 1, 1.10, 1, "0.00x", "Multiplies every hourly rate"),
    ("Lev_Win", "Win-rate multiplier", 1, 1, 0.70, "0.00x", "Pipeline only: more leads needed"),
    ("Lev_DSO", "Extra payment days", 0, 0, 30, "int", "Clients pay later"),
    ("Lev_Delay", "Hire delay (months)", 0, 0, 2, "int", "Every planned hire moves later; hires past month 36 drop out"),
    ("Lev_Repeat", "Repeat-revenue share change (points)", 0, 0.15, 0, "+0.0%;-0.0%;0.0%", "Pipeline only: fewer new deals needed"),
]
for name, label, b, u, d, fmt, note in LEV:
    cell(inp, f"B{r}", label)
    for col, v in zip("CDE", (b, u, d)):
        cell(inp, f"{col}{r}", v, inp=True, fmt=fmt)
    cell(inp, f"F{r}", note, color="595959", italic=True)
    nm(name, f"Inputs!$C${r}:$E${r}")
    r += 1
for row in inp.iter_rows(min_row=4, max_row=r, min_col=6, max_col=6):
    for c in row:
        c.alignment = Alignment(wrap_text=True, vertical="top")
inp.freeze_panes = "A4"
print_setup(inp, landscape=False)

# ===========================================================================
# Roles
# ===========================================================================
ROLES = [
    ("Rajesh – MD and SAP data lead (part billable)", "Germany", "Billable", "SAP data", "Yes", "Founder; billable time capped at 35%"),
    ("SAP data consultant (5–8 yrs)", "Delhi", "Billable", "SAP data", "Yes", "Salary €1,200–1,400 + 25–30% loading"),
    ("Embedded software engineer (4–8 yrs)", "Delhi", "Billable", "Embedded", "Yes", "Lead time included in rate"),
    ("German consultant via partner consultancy", "Germany", "Billable", "Partner consultants", "No", "€950/day billed, €780/day paid to partner; cost only when billed"),
    ("Onsite consultant on EU Blue Card", "Germany", "Billable", "Onsite Blue Card", "Yes", "Moved from Delhi team from year 2; €800/day"),
    ("Delivery lead, Delhi (10+ yrs)", "Delhi", "Delivery lead (COGS)", "None", "No", "1 lead per 8–10 engineers"),
    ("Jaswinder – Delivery Head", "Delhi", "Overhead", "None", "No", "Founder pay"),
    ("Marketing manager (part-time)", "Germany", "Overhead", "None", "No", "15–20 h a week, freelance or Werkstudent"),
    ("Digital marketing executive (1–3 yrs)", "Delhi", "Overhead", "None", "No", "Books meetings for both founders"),
    ("HR and talent acquisition", "Delhi", "Overhead", "None", "No", "Sources profiles, client interviews, offers"),
    ("Account manager, Germany", "Germany", "Overhead", "None", "No", "Frees Rajesh's selling time"),
]
NR = len(ROLES)
ro = wb.create_sheet("Roles")
setup_sheet(ro, T, widths={"A": 3, "B": 44, "C": 11, "D": 20, "E": 10, "F": 13, "G": 12, "H": 12, "I": 12, "J": 20, "K": 14, "L": 14, "M": 15, "N": 13, "O": 52})
title_block(ro, "Roles: cost, rate and utilization", "One row per role, in the same order as the Model sheets. Change cream cells only.", T, width_cols=15)
header_row(ro, 5, 2, ["Role", "Where", "Type", "Start count", "Monthly cost (€)", "Hourly rate (€)", "Utilization", "Scenario util. shock", "Revenue line", "Break-even rate (€/h)", "Rate ÷ break-even", "Monthly cost (₹)", "Hourly rate (₹)", "Note"], T, height=32)
R0 = 6
for i, (role, where, typ, line, shock, note) in enumerate(ROLES):
    rc = cfg["roles"][i]
    rr = R0 + i
    ro.cell(row=rr, column=2, value=role)
    ro.cell(row=rr, column=3, value=where)
    ro.cell(row=rr, column=4, value=typ)
    ro.cell(row=rr, column=5, value=rc.get("start_count", 0))
    ro.cell(row=rr, column=6, value=rc["monthly_cost"])
    ro.cell(row=rr, column=7, value=rc.get("hourly_rate"))
    ro.cell(row=rr, column=8, value=rc.get("utilization"))
    ro.cell(row=rr, column=9, value=shock)
    ro.cell(row=rr, column=10, value=line)
    ro.cell(row=rr, column=11, value=f'=IF(AND($D{rr}="Billable",$H{rr}>0),$F{rr}/(InpHours*$H{rr}),"")')
    ro.cell(row=rr, column=12, value=f'=IF(K{rr}="","",G{rr}/K{rr})')
    ro.cell(row=rr, column=13, value=f"=F{rr}*InpFX")
    ro.cell(row=rr, column=14, value=f'=IF(G{rr}="","",G{rr}*InpFX)')
    ro.cell(row=rr, column=15, value=note)
style_table(ro, R0, R0 + NR - 1, 2, 15, T, formats={5: "int", 6: EUR, 7: "€#,##0.00", 8: "0%", 11: "€#,##0.00", 12: "0.00x", 13: INR_FULL, 14: "₹#,##0"},
            input_cols=[2, 3, 4, 5, 6, 7, 8, 9, 10], autofilter=False)
for rr in range(R0, R0 + NR):
    ro.cell(row=rr, column=15).alignment = Alignment(wrap_text=True, vertical="top")
    ro.row_dimensions[rr].height = 28
add_list_validation(ro, f"D{R0}:D{R0+NR-1}", "=Lists!$E$2:$E$4")
add_list_validation(ro, f"I{R0}:I{R0+NR-1}", "=Lists!$C$2:$C$3")
add_list_validation(ro, f"J{R0}:J{R0+NR-1}", "=Lists!$F$2:$F$6")
cf_traffic_icons(ro, f"L{R0}:L{R0+4}", 0.3, 0.6)
rr = R0 + NR + 1
cell(ro, f"B{rr}", "Benchmarks: rate ÷ break-even should be 2x or more for offshore roles and 1.6x or more for onsite roles. "
     "Break-even rate = monthly cost ÷ (hours × utilization).", italic=True, color="595959")
ro.freeze_panes = "C6"
print_setup(ro)

# ===========================================================================
# Hiring grid
# ===========================================================================
hi = wb.create_sheet("Hiring")
widths = {"A": 3, "B": 44, "C": 9, "D": 9}
for m in range(36):
    widths[CL(5 + m)] = 5
setup_sheet(hi, T, widths=widths)
title_block(hi, "Hiring plan: new people per month (base timing)", "Type how many join in each month. The Downside scenario delays every hire by the lever on Inputs.", T, width_cols=40)
header_row(hi, 5, 2, ["Role", "Start", "Hires"] + [m + 1 for m in range(36)], T)
for i in range(NR):
    rr = R0 + i
    hi.cell(row=rr, column=2, value=f"=Roles!B{rr}")
    hi.cell(row=rr, column=3, value=f"=Roles!E{rr}")
    hi.cell(row=rr, column=4, value=f"=SUM(E{rr}:AN{rr})")
    for h in cfg["roles"][i].get("hires", []):
        hi.cell(row=rr, column=4 + h["month"], value=h["count"])
style_table(hi, R0, R0 + NR - 1, 2, 40, T, formats={3: "int", 4: "int"}, input_cols=list(range(5, 41)), autofilter=False)
for rr in range(R0, R0 + NR):
    for cc in range(5, 41):
        hi.cell(row=rr, column=cc).alignment = Alignment(horizontal="center")
total_row(hi, R0 + NR, 2, 40, T, label="Total", sum_cols=range(3, 41), data_first=R0, data_last=R0 + NR - 1, fmt="int")
cf_two_color(hi, f"E{R0}:AN{R0+NR-1}", T)
hi.freeze_panes = "E6"
print_setup(hi)

# ===========================================================================
# Model sheets (one per scenario)
# ===========================================================================
MC0, MC1 = 5, 40  # E..AN
ME, MZ = "E", "AN"
ROW = {}
def model_sheet(scn):
    ws = wb.create_sheet(f"Model_{scn}")
    w = {"A": 3, "B": 46, "C": 16, "D": 12}
    for m in range(36):
        w[CL(MC0 + m)] = 11
    setup_sheet(ws, T, widths=w, zoom=90)
    title_block(ws, f"Monthly model: {scn} scenario", "All cells are formulas. Months run across; same column = same month on every Model sheet.", T, width_cols=16)
    cell(ws, "B3", "Scenario", bold=True)
    c = cell(ws, "C3", scn, bold=True, color=T["accent"])
    r = 5
    params = [("Utilization change", "Lev_Util", "+0.0%;-0.0%;0.0%"), ("Rate multiplier", "Lev_Rate", "0.00x"),
              ("Win-rate multiplier", "Lev_Win", "0.00x"), ("Extra payment days", "Lev_DSO", "0"),
              ("Hire delay (months)", "Lev_Delay", "0"), ("Repeat-share change", "Lev_Repeat", "+0.0%;-0.0%;0.0%")]
    for label, name, fmt in params:
        cell(ws, f"B{r}", label)
        cell(ws, f"C{r}", f"=INDEX({name},1,MATCH($C$3,ScnNames,0))", fmt=fmt)
        ROW[name] = r
        r += 1
    def rowlab(r, text, bold=False, fill_=None):
        c = ws.cell(row=r, column=2, value=text)
        c.font = Font(name=F, size=10, bold=bold, color=T["dark"] if bold else "000000")
        if fill_:
            for cc in range(2, MC1 + 1):
                ws.cell(row=r, column=cc).fill = fill(fill_)
    def fill_row(r, f, fmt="#,##0", bold=False, total=False):
        for m in range(36):
            col = CL(MC0 + m)
            prev = CL(MC0 + m - 1)
            c = ws.cell(row=r, column=MC0 + m, value=f.replace("{c}", col).replace("{p}", prev))
            c.number_format = FMT.get(fmt, fmt)
            c.font = Font(name=F, size=10, bold=bold or total, color=T["dark"] if total else "000000")
            if total:
                c.fill = fill(T["mid"])
        if total:
            ws.cell(row=r, column=2).fill = fill(T["mid"])
            ws.cell(row=r, column=2).font = Font(name=F, size=10, bold=True, color=T["dark"])
    def sec(r, text):
        c = ws.cell(row=r, column=2, value=text)
        c.font = Font(name=F, size=11, bold=True, color="FFFFFF")
        for cc in range(2, MC1 + 1):
            ws.cell(row=r, column=cc).fill = fill(T["primary"])
    # timeline
    r = 13
    header_row(ws, r, 2, ["Month", "", ""], T)
    fill_row(r, "=COLUMN()-4", "0", bold=True)
    for m in range(36):
        c = ws.cell(row=r, column=MC0 + m); c.fill = fill(T["primary"]); c.font = Font(name=F, bold=True, color="FFFFFF"); c.alignment = Alignment(horizontal="center")
    ROW["month"] = 13
    rowlab(14, "Year"); fill_row(14, "=INT(({c}13-1)/12)+1", "0"); ROW["year"] = 14
    rowlab(15, "Month starting"); fill_row(15, "=EDATE(InpStart,{c}13-1)", "mmm-yy"); ROW["date"] = 15
    rowlab(16, "Demand ramp"); fill_row(16, "=MIN(1,{c}13/InpDemandRamp)", "0%"); ROW["rf"] = 16
    rowlab(17, "Rate index"); fill_row(17, "=(1+InpRateGrowth)^({c}14-1)", "0.000"); ROW["ri"] = 17
    rowlab(18, "Salary index"); fill_row(18, "=(1+InpSalaryGrowth)^({c}14-1)", "0.000"); ROW["si"] = 18
    # hires
    H0 = 21; sec(20, "New hires in the month (after scenario delay)")
    for i in range(NR):
        rr = H0 + i; rk = R0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        fill_row(rr, f"=IF({{c}}$13-$C${ROW['Lev_Delay']}>=1,N(INDEX(Hiring!$E${rk}:$AN${rk},1,{{c}}$13-$C${ROW['Lev_Delay']})),0)", "0;-0;")
    # headcount
    HC0 = H0 + NR + 2; sec(HC0 - 1, "Headcount at month end")
    for i in range(NR):
        rr = HC0 + i; rk = R0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        fill_row(rr, f"=Roles!$E${rk}+SUM($E{H0+i}:{{c}}{H0+i})", "0")
    HCT = HC0 + NR; rowlab(HCT, "Total headcount"); fill_row(HCT, f"=SUM({{c}}{HC0}:{{c}}{HCT-1})", "0", total=True)
    ROW["hc0"], ROW["hct"] = HC0, HCT
    # billed hours
    BH0 = HCT + 3; sec(BH0 - 1, "Billed hours")
    ws.cell(row=BH0 - 1, column=3, value="Util. used").font = Font(name=F, bold=True, color="FFFFFF")
    ws.cell(row=BH0 - 1, column=4, value="Billable").font = Font(name=F, bold=True, color="FFFFFF")
    for i in range(NR):
        rr = BH0 + i; rk = R0 + i; hr = H0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        c = ws.cell(row=rr, column=3, value=f'=MAX(0,N(Roles!$H${rk})+IF(Roles!$I${rk}="Yes",$C${ROW["Lev_Util"]},0))'); c.number_format = "0%"
        c = ws.cell(row=rr, column=4, value=f'=IF(Roles!$D${rk}="Billable",1,0)'); c.number_format = "0"
        hf = f"(({{c}}$13-$E$13:$AN$13+1)/InpNewHireRamp+1-ABS(({{c}}$13-$E$13:$AN$13+1)/InpNewHireRamp-1))/2"
        f = (f"=$D{rr}*InpHours*$C{rr}*(Roles!$E${rk}*{{c}}$16+SUMPRODUCT($E{hr}:$AN{hr},--($E$13:$AN$13<={{c}}$13),"
             f"(({{c}}$16+{hf})-ABS({{c}}$16-{hf}))/2))")
        fill_row(rr, f, "#,##0")
    BHT = BH0 + NR; rowlab(BHT, "Total billed hours"); fill_row(BHT, f"=SUM({{c}}{BH0}:{{c}}{BHT-1})", "#,##0", total=True)
    rowlab(BHT + 1, "Capacity hours (billable heads × hours)"); fill_row(BHT + 1, f"=SUMPRODUCT($D${BH0}:$D${BHT-1},{{c}}{HC0}:{{c}}{HCT-1})*InpHours", "#,##0")
    rowlab(BHT + 2, "Billable utilization"); fill_row(BHT + 2, f"=IF({{c}}{BHT+1}>0,{{c}}{BHT}/{{c}}{BHT+1},0)", "0%")
    ROW["util"] = BHT + 2
    # revenue
    RV0 = BHT + 5; sec(RV0 - 1, "Revenue (€)")
    ws.cell(row=RV0 - 1, column=3, value="Line").font = Font(name=F, bold=True, color="FFFFFF")
    for i in range(NR):
        rr = RV0 + i; rk = R0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        ws.cell(row=rr, column=3, value=f"=Roles!$J${rk}")
        fill_row(rr, f"={{c}}{BH0+i}*N(Roles!$G${rk})*$C${ROW['Lev_Rate']}*{{c}}$17", EUR)
    RVT = RV0 + NR; rowlab(RVT, "Total revenue"); fill_row(RVT, f"=SUM({{c}}{RV0}:{{c}}{RVT-1})", EUR, total=True)
    ROW["rev"] = RVT
    RL0 = RVT + 2
    for j, line in enumerate(REV_LINES):
        rowlab(RL0 + j, line)
        fill_row(RL0 + j, f"=SUMIF($C${RV0}:$C${RVT-1},$B{RL0+j},{{c}}{RV0}:{{c}}{RVT-1})", EUR)
    ROW["lines"] = RL0
    # delivery cost
    DC0 = RL0 + 6; sec(DC0 - 1, "Delivery cost (€): billable staff, partners and delivery leads")
    ws.cell(row=DC0 - 1, column=3, value="In COGS").font = Font(name=F, bold=True, color="FFFFFF")
    for i in range(NR):
        rr = DC0 + i; rk = R0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        c = ws.cell(row=rr, column=3, value=f'=IF(Roles!$D${rk}="Overhead",0,1)'); c.number_format = "0"
        fill_row(rr, f"={{c}}{HC0+i}*Roles!$F${rk}*{{c}}$18*$C{rr}", EUR)
    DCT = DC0 + NR; rowlab(DCT, "Total delivery cost"); fill_row(DCT, f"=SUM({{c}}{DC0}:{{c}}{DCT-1})", EUR, total=True)
    rowlab(DCT + 1, "Gross profit"); fill_row(DCT + 1, f"={{c}}{RVT}-{{c}}{DCT}", EUR, bold=True)
    rowlab(DCT + 2, "Gross margin"); fill_row(DCT + 2, f"=IF({{c}}{RVT}>0,{{c}}{DCT+1}/{{c}}{RVT},0)", PCT)
    ROW["dc"], ROW["gp"] = DCT, DCT + 1
    # opex
    OP0 = DCT + 5; sec(OP0 - 1, "Operating costs (€)")
    for i in range(NR):
        rr = OP0 + i; rk = R0 + i
        rowlab(rr, f"=Roles!$B${rk}")
        fill_row(rr, f"={{c}}{HC0+i}*Roles!$F${rk}*{{c}}$18*(1-$C{DC0+i})", EUR)
    OPP = OP0 + NR; rowlab(OPP, "Overhead payroll"); fill_row(OPP, f"=SUM({{c}}{OP0}:{{c}}{OPP-1})", EUR, total=True)
    rowlab(OPP + 1, "Marketing"); fill_row(OPP + 1, f"=InpMktPct*{{c}}{RVT}+InpMktFixed", EUR)
    rowlab(OPP + 2, "Sales commissions"); fill_row(OPP + 2, f"=InpCommission*{{c}}{RVT}", EUR)
    rowlab(OPP + 3, "Rent"); fill_row(OPP + 3, "=InpRent", EUR)
    rowlab(OPP + 4, "Tools and licences"); fill_row(OPP + 4, f"=InpTools*{{c}}{HCT}", EUR)
    rowlab(OPP + 5, "Admin, legal, tax, insurance, travel"); fill_row(OPP + 5, "=InpAdmin", EUR)
    OPT = OPP + 6; rowlab(OPT, "Total operating costs"); fill_row(OPT, f"={{c}}{OPP}+SUM({{c}}{OPP+1}:{{c}}{OPP+5})", EUR, total=True)
    ROW["opp"], ROW["opt"] = OPP, OPT
    # P&L bottom
    EB = OPT + 2
    rowlab(EB, "EBITDA"); fill_row(EB, f"={{c}}{DCT+1}-{{c}}{OPT}", EUR, total=True)
    rowlab(EB + 1, "EBITDA margin"); fill_row(EB + 1, f"=IF({{c}}{RVT}>0,{{c}}{EB}/{{c}}{RVT},0)", PCT)
    rowlab(EB + 2, "Tax (30% of positive EBITDA)"); fill_row(EB + 2, f"=MAX(0,{{c}}{EB})*InpTax", EUR)
    rowlab(EB + 3, "Net profit"); fill_row(EB + 3, f"={{c}}{EB}-{{c}}{EB+2}", EUR, bold=True)
    ROW["eb"], ROW["tax"], ROW["net"] = EB, EB + 2, EB + 3
    # cash
    CA = EB + 6; sec(CA - 1, "Cash flow (€)")
    rowlab(CA, "Receivables at month end"); fill_row(CA, f"={{c}}{RVT}*(InpDSO+$C${ROW['Lev_DSO']})/30", EUR)
    rowlab(CA + 1, "Cash collected from clients"); fill_row(CA + 1, f"={{c}}{RVT}-({{c}}{CA}-{{p}}{CA})", EUR)
    rowlab(CA + 2, "Funding received"); fill_row(CA + 2, f"=SUMIF(Fund_Month,{{c}}$13,Fund_Amt)", EUR)
    rowlab(CA + 3, "Cash paid out (delivery + opex + tax)"); fill_row(CA + 3, f"={{c}}{DCT}+{{c}}{OPT}+{{c}}{EB+2}", EUR)
    rowlab(CA + 4, "Closing cash"); fill_row(CA + 4, f"={{p}}{CA+4}+{{c}}{CA+1}+{{c}}{CA+2}-{{c}}{CA+3}", EUR, total=True)
    c = ws.cell(row=CA + 4, column=4, value="=InpOpeningCash"); c.number_format = EUR
    ws.cell(row=CA + 4, column=3, value="Opening →").alignment = Alignment(horizontal="right")
    rowlab(CA + 5, "Helper: month number if EBITDA > 0"); fill_row(CA + 5, f"=IF({{c}}{EB}>0,{{c}}$13,999)", "0")
    ROW["ar"], ROW["cash"], ROW["pos"] = CA, CA + 4, CA + 5
    cf_negative_red(ws, f"E{CA+4}:AN{CA+4}", T)
    cf_negative_red(ws, f"E{EB}:AN{EB}", T)
    ws.freeze_panes = "E14"
    print_setup(ws)
    return ws

for s in LISTS["Scenario"]:
    model_sheet(s)
ROWS = dict(ROW)

def mref(scn, key):
    r = ROWS[key]
    return f"Model_{scn}!$E${r}:$AN${r}"

# ===========================================================================
# Annual (all scenarios)
# ===========================================================================
an = wb.create_sheet("Annual")
setup_sheet(an, T, widths={"A": 3, "B": 40, "C": 13, "D": 13, "E": 13, "F": 3, "G": 13, "H": 13, "I": 13, "J": 3, "K": 13, "L": 13, "M": 13})
title_block(an, "Annual results by scenario", "Year 1 = 2027. All values are formulas summing the Model sheets.", T, width_cols=13)
SCOL = {"Base": 3, "Upside": 7, "Downside": 11}
for s, c0 in SCOL.items():
    an.merge_cells(start_row=4, start_column=c0, end_row=4, end_column=c0 + 2)
    c = an.cell(row=4, column=c0, value=s); c.font = Font(name=F, bold=True, color="FFFFFF", size=11)
    c.alignment = Alignment(horizontal="center")
    for cc in range(c0, c0 + 3):
        an.cell(row=4, column=cc).fill = fill(T["accent"])
    header_row(an, 5, c0, ["2027 (Y1)", "2028 (Y2)", "2029 (Y3)"], T)
header_row(an, 5, 2, ["Measure"], T)
YR = ROWS["year"]
def ysum(s, key, y):
    return f"SUMIF(Model_{s}!$E${YR}:$AN${YR},{y},{mref(s, key)})"
def yrow(s, r, y):
    return f"SUMIF(Model_{s}!$E${YR}:$AN${YR},{y},Model_{s}!$E${r}:$AN${r})"
def yend(s, key, y):
    return f"INDEX({mref(s, key)},1,{y*12})"
ann_rows = []
A = {}
def arow(label, fn, fmt=EUR, bold=False, key=None, total=False):
    r = 6 + len(ann_rows)
    ann_rows.append(label)
    an.cell(row=r, column=2, value=label).font = Font(name=F, bold=bold or total, color=T["dark"] if (bold or total) else "000000")
    for s, c0 in SCOL.items():
        for y in (1, 2, 3):
            c = an.cell(row=r, column=c0 + y - 1, value="=" + fn(s, y, CL(c0 + y - 1), r))
            c.number_format = FMT.get(fmt, fmt)
            c.font = Font(name=F, bold=bold or total, color=T["dark"] if total else "000000")
            if total:
                c.fill = fill(T["mid"])
    if total:
        an.cell(row=r, column=2).fill = fill(T["mid"])
    if key:
        A[key] = r
    return r
arow("Revenue", lambda s, y, c, r: ysum(s, "rev", y), total=True, key="rev")
for j, line in enumerate(REV_LINES):
    arow(f"   {line}", lambda s, y, c, r, j=j: yrow(s, ROWS["lines"] + j, y), key=f"line{j}")
arow("Delivery cost", lambda s, y, c, r: ysum(s, "dc", y), key="dc")
arow("Gross profit", lambda s, y, c, r: f"{c}{A['rev']}-{c}{A['dc']}", bold=True, key="gp")
arow("Gross margin", lambda s, y, c, r: f"IF({c}{A['rev']}>0,{c}{A['gp']}/{c}{A['rev']},0)", fmt=PCT, key="gm")
arow("Overhead payroll", lambda s, y, c, r: ysum(s, "opp", y), key="opp")
arow("Other operating costs", lambda s, y, c, r: f"{ysum(s, 'opt', y)}-{c}{A['opp']}", key="oth")
arow("Total operating costs", lambda s, y, c, r: f"{c}{A['opp']}+{c}{A['oth']}", key="opt")
arow("EBITDA", lambda s, y, c, r: f"{c}{A['gp']}-{c}{A['opt']}", total=True, key="eb")
arow("EBITDA margin", lambda s, y, c, r: f"IF({c}{A['rev']}>0,{c}{A['eb']}/{c}{A['rev']},0)", fmt=PCT, key="ebm")
arow("Tax", lambda s, y, c, r: ysum(s, "tax", y), key="tax")
arow("Net profit", lambda s, y, c, r: f"{c}{A['eb']}-{c}{A['tax']}", bold=True, key="net")
arow("Year-end headcount", lambda s, y, c, r: yend(s, "hct", y), fmt="0", key="hc")
arow("Average billable utilization", lambda s, y, c, r: f"{ysum(s, 'util', y)}/12", fmt="0%", key="ut")
arow("Revenue per head (average headcount)", lambda s, y, c, r: f"IF({ysum(s, 'hct', y)}>0,{c}{A['rev']}/({ysum(s, 'hct', y)}/12),0)", key="rph")
arow("Year-end receivables", lambda s, y, c, r: yend(s, "ar", y), key="ar")
arow("Year-end cash (before factoring)", lambda s, y, c, r: yend(s, "cash", y), total=True, key="cash")
r = 6 + len(ann_rows) + 1
cell(an, f"B{r}", "Pipeline needed", bold=True, color=T["dark"], size=11); r += 1
ann_rows += ["", ""]
arow("Revenue from new clients", lambda s, y, c, r: f"{c}{A['rev']}*(1-(InpRepeat+INDEX(Lev_Repeat,1,MATCH(\"{s}\",ScnNames,0))))", key="newrev")
arow("Deals to win", lambda s, y, c, r: f"{c}{A['newrev']}/InpDeal", fmt="0", key="deals")
arow("Opportunities", lambda s, y, c, r: f"{c}{A['deals']}/(InpWin*INDEX(Lev_Win,1,MATCH(\"{s}\",ScnNames,0)))", fmt="0", key="opps")
arow("Qualified leads", lambda s, y, c, r: f"{c}{A['opps']}/InpLeadOpp", fmt="0", key="leads")
arow("Qualified leads a month", lambda s, y, c, r: f"{c}{A['leads']}/12", fmt="0", key="lpm")
r = 6 + len(ann_rows) + 1
cell(an, f"B{r}", "Whole plan (36 months)", bold=True, color=T["dark"], size=11); r += 1
ann_rows += ["", ""]
def single(label, fn, fmt=EUR, key=None):
    r = 6 + len(ann_rows)
    ann_rows.append(label)
    an.cell(row=r, column=2, value=label).font = Font(name=F, bold=True, color=T["dark"])
    for s, c0 in SCOL.items():
        c = an.cell(row=r, column=c0, value="=" + fn(s))
        c.number_format = FMT.get(fmt, fmt)
        c.font = Font(name=F, bold=True)
        c.fill = fill(T["light"])
    A[key] = r
single("Lowest cash (before factoring)", lambda s: f"MIN({mref(s, 'cash')})", key="low")
single("Month of lowest cash", lambda s: f"INDEX(Model_{s}!$E$13:$AN$13,1,MATCH(MIN({mref(s, 'cash')}),{mref(s, 'cash')},0))", fmt="0", key="lowm")
single("First EBITDA-positive month", lambda s: f'IF(MIN({mref(s, "pos")})=999,"not reached",MIN({mref(s, "pos")}))', fmt="0", key="bem")
single("Operating costs in the lowest-cash month", lambda s: f"INDEX({mref(s, 'opt')},1,{CL(SCOL[s])}{A['lowm']})", key="optlow")
single("Funding reserve needed (lowest cash + reserve months of opex)", lambda s: f"MAX(0,-{CL(SCOL[s])}{A['low']})+InpReserveMonths*{CL(SCOL[s])}{A['optlow']}", key="reserve")
single("Covered by the factoring line?", lambda s: f'IF({CL(SCOL[s])}{A["reserve"]}<=InpFactoring,"✔ Yes","⚠ No")', fmt="@", key="covered")
for key in ("eb", "net", "cash", "low"):
    cf_negative_red(an, f"C{A[key]}:M{A[key]}", T)
an_last = an.max_row
mirror_inr(an, 4, an_last, 3, 13, 4, 15)
for s_, c0 in SCOL.items():
    an.merge_cells(start_row=4, start_column=c0 + 12, end_row=4, end_column=c0 + 14)
    an.cell(row=4, column=c0 + 12).value = f"{s_} (₹ crore)"
for c in range(15, 26):
    an.column_dimensions[CL(c)].width = 3 if c in (18, 22) else 13
an.column_dimensions["N"].width = 4
an.freeze_panes = "C6"
print_setup(an)

# ===========================================================================
# Lists
# ===========================================================================
li = wb.create_sheet("Lists")
setup_sheet(li, T, widths={"A": 3, "B": 14, "C": 10, "D": 14, "E": 22, "F": 22, "G": 8, "H": 10})
LCOL = [("B", "Scenario"), ("C", "YesNo"), ("D", "Status"), ("E", "RoleType"), ("F", "RevLine"), ("G", "HML"), ("H", "Result")]
for col, key in LCOL:
    li[f"{col}1"] = key
    li[f"{col}1"].font = Font(name=F, bold=True, color="FFFFFF"); li[f"{col}1"].fill = fill(T["primary"])
    for i, v in enumerate(LISTS[key]):
        li[f"{col}{i+2}"] = v
li.sheet_state = "visible"

# ===========================================================================
# Dashboard
# ===========================================================================
da = wb.create_sheet("Dashboard")
setup_sheet(da, T, widths={"A": 3, **{CL(c): 13 for c in range(2, 14)}, "N": 3, "O": 8})
title_block(da, "Germany IT services venture · 3-year plan 2027–2029", "[Company] GmbH (Frankfurt) + [Company] India Pvt Ltd (Delhi) · plan v1.2 · figures in EUR with ₹ equivalents", T, width_cols=13)
cell(da, "B4", "Scenario shown:", bold=True, color=T["dark"])
cell(da, "C4", "Base", inp=True, bold=True)
add_list_validation(da, "C4", "=Lists!$B$2:$B$4", prompt="Pick Base, Upside or Downside")
nm("DashScn", "Dashboard!$C$4")
cell(da, "O4", "=MATCH(DashScn,ScnNames,0)", color="BFBFBF")
nm("DashIdx", "Dashboard!$O$4")
cell(da, "D4", "← pick a scenario; every number below follows it", italic=True, color="595959")
def pick(key, y):
    return f"INDEX(Annual!$C${A[key]}:$M${A[key]},1,(DashIdx-1)*4+{y})"
MEUR = '€#,##0.00,,"M";[Red]-€#,##0.00,,"M"'
kpi_tile(da, "B6", "Revenue 2029", "=" + pick("rev", 3), T, fmt=MEUR, width=2)
kpi_tile(da, "D6", "EBITDA 2029", "=" + pick("eb", 3), T, fmt=EURK, width=2)
kpi_tile(da, "F6", "EBITDA margin 2029", "=" + pick("ebm", 3), T, fmt=PCT, width=2, color=T["good"])
kpi_tile(da, "H6", "People end 2029", "=" + pick("hc", 3), T, fmt="0", width=2, color=T["good"])
kpi_tile(da, "J6", "Lowest cash", "=" + pick("low", 1), T, fmt=EURK, width=2, color=T["warn"])
kpi_tile(da, "L6", "First EBITDA+ month", '="M"&' + pick("bem", 1), T, fmt="@", width=2, color=T["warn"])
da.merge_cells("H8:I8")
c = cell(da, "H8", '="Exchange rate ₹"&InpFX&" per €"', italic=True, color="595959", size=9); c.alignment = Alignment(horizontal="center")
def inr_cr(x):
    return f'IF({x}<0,"-","")&"₹"&TEXT(ABS({x})*InpFX/10000000,"#,##0.00")&" Cr"'
for col, key, y in [("B", "rev", 3), ("D", "eb", 3), ("J", "low", 1)]:
    c2 = CL(ord(col) - 64 + 1)
    da.merge_cells(f"{col}8:{c2}8")
    c = cell(da, f"{col}8", '="≈ "&' + inr_cr(pick(key, y)), italic=True, color="595959", size=11)
    c.alignment = Alignment(horizontal="center")
cell(da, "N8", None)
da.merge_cells("B9:M9")
cell(da, "B9", ("=DashScn&\" case: 2029 revenue \"&TEXT(" + pick("rev", 3) + ",\"€#,##0\")&\" with \"&TEXT(" + pick("ebm", 3) +
                ",\"0.0%\")&\" EBITDA. \"&IF(" + pick("low", 1) + "<0,\"⚠ Cash dips to \"&TEXT(" + pick("low", 1) +
                ",\"€#,##0\")&\" in month \"&" + pick("lowm", 1) + "&\" before factoring; reserve needed \"&TEXT(" + pick("reserve", 1) +
                ",\"€#,##0\")&IF(" + pick("reserve", 1) + "<=InpFactoring,\", which the factoring line covers.\",\", MORE than the factoring line.\"),\"✔ Cash never goes below zero.\")"),
     bold=True, color=T["dark"], size=11, wrap=True)
da["B9"].value = ("=DashScn&\" case: 2029 revenue \"&TEXT(" + pick("rev", 3) + ",\"€#,##0\")&\" (\"&" + inr_cr(pick("rev", 3)) +
    "&\") with \"&TEXT(" + pick("ebm", 3) + ",\"0.0%\")&\" EBITDA. \"&IF(" + pick("low", 1) + "<0,\"⚠ Cash dips to \"&TEXT(" + pick("low", 1) +
    ",\"€#,##0\")&\" (\"&" + inr_cr(pick("low", 1)) + "&\") in month \"&" + pick("lowm", 1) + "&\" before factoring; reserve needed \"&TEXT(" + pick("reserve", 1) +
    ",\"€#,##0\")&\" (\"&" + inr_cr(pick("reserve", 1)) + "&\")\"&IF(" + pick("reserve", 1) + "<=InpFactoring,\", which the factoring line covers.\",\", MORE than the factoring line.\"),\"✔ Cash never goes below zero.\")")
da.row_dimensions[9].height = 36
da.merge_cells("B10:M10")
cell(da, "B10", "=\"Scorecard verdict: \"&Verdict", bold=True, size=11, color=T["accent"])
# chart data blocks
CD = 52
cell(da, f"B{CD-1}", "Chart data (formulas; do not edit)", bold=True, color="7F7F7F")
header_row(da, CD, 2, ["Year"] + REV_LINES, T)
for y in (1, 2, 3):
    cell(da, f"B{CD+y}", f"{2026+y}")
    for j in range(4):
        cell(da, f"{CL(3+j)}{CD+y}", "=" + pick(f"line{j}", y), fmt=EUR)
CE = CD + 6
header_row(da, CE, 2, ["Year", "Base", "Upside", "Downside"], T)
for y in (1, 2, 3):
    cell(da, f"B{CE+y}", f"{2026+y}")
    for k, s in enumerate(LISTS["Scenario"]):
        cell(da, f"{CL(3+k)}{CE+y}", f"=Annual!{CL(SCOL[s]+y-1)}{A['eb']}", fmt=EUR)
bar_chart(da, "B12", da, (2, CD + 1, 2, CD + 3), (3, CD, 6, CD + 3), "Revenue by service line (selected scenario)", T,
          stacked=True, width=15.5, height=7.5, y_fmt='€#,##0,"k"')
bar_chart(da, "H12", da, (2, CE + 1, 2, CE + 3), (3, CE, 5, CE + 3), "EBITDA by year and scenario", T,
          width=15.5, height=7.5, y_fmt='€#,##0,"k"')
print_setup(da, area="A1:N47")
da.page_setup.fitToHeight = 1

# ===========================================================================
# Monthly (readable monthly view + cash chart)
# ===========================================================================
mo = wb.create_sheet("Monthly")
setup_sheet(mo, T, widths={"A": 3, "B": 8, "C": 10, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 11, "J": 11, "K": 14, "L": 14, "M": 14})
title_block(mo, "Monthly view", "Columns D–J follow the scenario picked on the Dashboard; K–M show cash for all three scenarios; N–R repeat the money columns in ₹ lakh.", T, width_cols=18)
header_row(mo, 4, 2, ["Month", "Starting", "Revenue", "Delivery cost", "Gross profit", "Operating costs", "EBITDA", "Headcount", "Utilization", "Cash: Base", "Cash: Upside", "Cash: Downside"], T, height=30)
def chooser(key, m):
    return f"INDEX(CHOOSE(DashIdx,{mref('Base', key)},{mref('Upside', key)},{mref('Downside', key)}),1,{m})"
for m in range(1, 37):
    rr = 4 + m
    cell(mo, f"B{rr}", f"=Model_Base!{CL(MC0+m-1)}$13", fmt="0")
    cell(mo, f"C{rr}", f"=Model_Base!{CL(MC0+m-1)}$15", fmt="mmm-yy")
    for col, key in zip("DEFGHIJ", ["rev", "dc", "gp", "opt", "eb", "hct", "util"]):
        cell(mo, f"{col}{rr}", "=" + chooser(key, f"$B{rr}"), fmt=("0%" if key == "util" else ("0" if key == "hct" else EUR)))
    for col, s in zip("KLM", LISTS["Scenario"]):
        cell(mo, f"{col}{rr}", f"=INDEX({mref(s, 'cash')},1,$B{rr})", fmt=EUR)
style_table(mo, 5, 40, 2, 13, T, formats={2: "0", 3: "mmm-yy", 4: EUR, 5: EUR, 6: EUR, 7: EUR, 8: EUR, 9: "0", 10: "0%", 11: EUR, 12: EUR, 13: EUR}, autofilter=False)
cf_negative_red(mo, "H5:H40", T)
cf_negative_red(mo, "K5:M40", T)
header_row(mo, 4, 14, ["Revenue (₹ L)", "EBITDA (₹ L)", "Cash Base (₹ L)", "Cash Upside (₹ L)", "Cash Downside (₹ L)"], T, height=30)
for rr in range(5, 41):
    for col, srcc in zip("NOPQR", "DHKLM"):
        cell(mo, f"{col}{rr}", f"={srcc}{rr}*InpFX/100000", fmt=INR_L)
style_table(mo, 5, 40, 14, 18, T, formats={c: INR_L for c in range(14, 19)}, autofilter=False)
for col in "NOPQR":
    mo.column_dimensions[col].width = 14
mo.freeze_panes = "D5"
line_chart(da, "B28", mo, (3, 5, 3, 40), (11, 4, 13, 40), "Month-end cash by scenario, before factoring (€)", T, width=30.5, height=8.5)
line_chart(mo, "T4", mo, (3, 5, 3, 40), (4, 4, 4, 40), "Monthly revenue (selected scenario)", T, width=18, height=8)
print_setup(mo)

# ===========================================================================
# Scenarios
# ===========================================================================
sc = wb.create_sheet("Scenarios")
setup_sheet(sc, T, widths={"A": 3, "B": 14, "C": 13, "D": 13, "E": 13, "F": 13, "G": 12, "H": 14, "I": 12, "J": 15, "K": 14})
title_block(sc, "Scenario comparison", "Downside: utilization –10 points, win rate –30%, clients pay 30 days later, every hire 2 months late. Upside: rates +10%, repeat business +15 points.", T, width_cols=11)
header_row(sc, 4, 2, ["Scenario", "Revenue 2027", "Revenue 2028", "Revenue 2029", "EBITDA 2029", "EBITDA % 2029", "Lowest cash", "Month", "Reserve needed", "Factoring covers?"], T, height=32)
for k, s in enumerate(["Downside", "Base", "Upside"]):
    rr = 5 + k
    c0 = SCOL[s]
    cell(sc, f"B{rr}", s, bold=True)
    for j, y in enumerate((1, 2, 3)):
        cell(sc, f"{CL(3+j)}{rr}", f"=Annual!{CL(c0+y-1)}{A['rev']}", fmt=EUR)
    cell(sc, f"F{rr}", f"=Annual!{CL(c0+2)}{A['eb']}", fmt=EUR)
    cell(sc, f"G{rr}", f"=Annual!{CL(c0+2)}{A['ebm']}", fmt=PCT)
    cell(sc, f"H{rr}", f"=Annual!{CL(c0)}{A['low']}", fmt=EUR)
    cell(sc, f"I{rr}", f"=Annual!{CL(c0)}{A['lowm']}", fmt="0")
    cell(sc, f"J{rr}", f"=Annual!{CL(c0)}{A['reserve']}", fmt=EUR)
    cell(sc, f"K{rr}", f"=Annual!{CL(c0)}{A['covered']}")
style_table(sc, 5, 7, 2, 11, T, formats={3: EUR, 4: EUR, 5: EUR, 6: EUR, 7: PCT, 8: EUR, 9: "0", 10: EUR}, autofilter=False)
for rr in range(5, 8):
    sc[f"B{rr}"].font = Font(name=F, bold=True)
cf_negative_red(sc, "H5:H7", T)
cf_heatmap(sc, "G5:G7", T)
cell(sc, "B9", "How the levers are set: see Inputs → Scenario levers. Change a lever and every number here, on Annual and on the Dashboard, updates.", italic=True, color="595959")
cell(sc, "B10", "Funding reserve rule: lowest cash before factoring, plus 3 months of operating costs at that point. A factoring line of up to €500k covers the downside because receivables reach €0.6–0.85M by 2029.", italic=True, color="595959")
bar_chart(sc, "B12", sc, (2, 5, 2, 7), (3, 4, 5, 7), "Revenue by scenario (€)", T, width=17, height=7.5, y_fmt='€#,##0,"k"')
bar_chart(sc, "H12", sc, (2, 5, 2, 7), (8, 4, 8, 7), "Lowest cash before factoring (€)", T, width=12, height=7.5, y_fmt='€#,##0,"k"')
cell(sc, "B29", "Same comparison in ₹ crore (at the exchange rate on Inputs)", bold=True, color=T["dark"], size=11)
mirror_inr(sc, 4, 7, 2, 11, 30, 2)
print_setup(sc)

# ===========================================================================
# Text / detail sheets
# ===========================================================================
class Doc:
    def __init__(self, name, title, sub, widths):
        self.ws = wb.create_sheet(name)
        self.widths = widths
        w = {"A": 3}
        for i, x in enumerate(widths):
            w[CL(2 + i)] = x
        setup_sheet(self.ws, T, widths=w)
        title_block(self.ws, title, sub, T, width_cols=len(widths) + 1)
        self.r = 4
        self.last = CL(1 + len(widths))
        self.total_w = sum(widths)
        print_setup(self.ws, landscape=True)
    def h(self, text):
        c = self.ws.cell(row=self.r, column=2, value=text)
        c.font = Font(name=F, size=12, bold=True, color=T["dark"])
        for cc in range(2, 2 + len(self.widths)):
            self.ws.cell(row=self.r, column=cc).border = Border(bottom=Side(style="medium", color=T["accent"]))
        self.ws.row_dimensions[self.r].height = 20
        self.r += 1
    def p(self, text, italic=False, bold=False, color=None):
        self.ws.merge_cells(f"B{self.r}:{self.last}{self.r}")
        c = self.ws.cell(row=self.r, column=2, value=text)
        c.font = Font(name=F, size=10, italic=italic, bold=bold, color=color or "000000")
        c.alignment = Alignment(wrap_text=True, vertical="top")
        self.ws.row_dimensions[self.r].height = 14 * lines_for(text, self.total_w) + 3
        self.r += 1
    def bullets(self, items):
        for it in items:
            self.p("•  " + it)
    def gap(self, n=1):
        self.r += n
    def table(self, headers, rows, fmts=None, inputs=None, wraps=True):
        ws = self.ws
        header_row(ws, self.r, 2, headers, T, height=max(22, 14 * max(lines_for(h, self.widths[i]) for i, h in enumerate(headers)) + 6))
        first = self.r + 1
        for k, row in enumerate(rows):
            rr = first + k
            hmax = 1
            for i, v in enumerate(row):
                ws.cell(row=rr, column=2 + i, value=v)
                hmax = max(hmax, lines_for(v, self.widths[i]))
            ws.row_dimensions[rr].height = 13.5 * hmax + 4
        last = first + len(rows) - 1
        style_table(ws, first, last, 2, 1 + len(headers), T, formats=fmts or {}, input_cols=inputs or [], autofilter=False)
        for rr in range(first, last + 1):
            for cc in range(2, 2 + len(headers)):
                ws.cell(row=rr, column=cc).alignment = Alignment(wrap_text=wraps, vertical="top")
        self.r = last + 2
        return first, last

STATUS_MAP = {"Done": "good", "Blocked": "bad", "In progress": "warn"}
def status_col(ws, rng):
    add_list_validation(ws, rng, "=Lists!$D$2:$D$5")
    cf_status(ws, rng, STATUS_MAP, T)

# ---- Plan summary
d = Doc("Summary", "Plan summary", "3-year business plan 2027–2029 · version 1.2 · 18 Dec 2026", [30, 16, 16, 16, 60])
d.h("Headline")
d.p("Go, with one condition. Year 3 base revenue is €3.83M at 20% EBITDA, and base-case cash stays almost positive on €200k start funding. "
    "The condition: a factoring line of up to €500k must be ready before month 6, because the downside case needs it. "
    "The biggest risk is Rajesh's time: he is both the main seller and the SAP data lead.", bold=True, color=T["dark"])
d.gap()
d.h("Executive summary")
d.p("We copy Swedium Global's model, built around what the two founders have delivered for 20+ years: SAP data management (Rajesh) and embedded and semiconductor software (Jaswinder). "
    "Engineers sit in Jaswinder's Delhi office and serve German clients, a German GmbH holds the contracts, and German partner consultancies supply local consultants when a client needs someone on site.")
d.bullets([
    "Company: [Company] GmbH in Frankfurt (contracts, invoicing, AÜG licence) and [Company] India Pvt Ltd in Delhi (delivery, hiring, lead generation), owned by the GmbH.",
    "Founders: Rajesh Bhardwaj, Managing Director (German citizen, 26 years in SAP data and S/4HANA delivery at SAP, IBM, Deloitte, Syniti and NTT DATA). Jaswinder Singh, Delivery Head (21 years in embedded and semiconductor software at NXP and PureSoftware; formerly Director Engineering at Swedium).",
    "Two service lines only: (1) SAP data management for S/4HANA: migration, MDG, data quality and governance. (2) Embedded and semiconductor software: Linux BSP, SoC bring-up, drivers, networking, 5G and test automation.",
    "Delivery: offshore pods in Delhi at €28–32 an hour; Rajesh as hands-on SAP data lead; German consultants through partner consultancies when a client needs local, German-speaking or on-site staff.",
    "Growth team from month 1: part-time marketer in Germany, digital marketing executive in Delhi (1–3 years) who books meetings for both founders, and one HR person who sources profiles, sets up client interviews and issues offers.",
    "Tailwind: the EU–India FTA (signed 16 Dec 2026) binds EU market access for Indian IT services and eases short business travel and postings. It does not solve GDPR data transfer, which we handle by contract.",
    "Funding: €200k (€25k share capital, €75k founders, €100k KfW start-up loan) plus a factoring line of up to €500k in reserve.",
])
d.gap()
d.h("Base case at a glance (live from the model)")
rows = []
for label, key, fmt in [("Revenue", "rev", EUR), ("Gross margin", "gm", PCT), ("EBITDA", "eb", EUR), ("EBITDA margin", "ebm", PCT),
                        ("People at year end", "hc", "0"), ("Year-end cash (before factoring)", "cash", EUR), ("Qualified leads needed a month", "lpm", "0")]:
    rows.append([label] + [f"=Annual!{CL(3+y)}{A[key]}" for y in range(3)] + [""])
f1, l1 = d.table(["Measure", "2027 (Y1)", "2028 (Y2)", "2029 (Y3)", "Comment"], rows)
for k, (label, key, fmt) in enumerate([("", "rev", EUR), ("", "gm", PCT), ("", "eb", EUR), ("", "ebm", PCT), ("", "hc", "0"), ("", "cash", EUR), ("", "lpm", "0")]):
    for cc in (3, 4, 5):
        d.ws.cell(row=f1 + k, column=cc).number_format = fmt
d.ws.cell(row=f1, column=6, value="2028 grows ~220%: first full year of a team already hired")
d.ws.cell(row=f1 + 1, column=6, value="Partner consultants (18% margin) hold it down; Delhi pods behind them lift it")
d.ws.cell(row=f1 + 5, column=6, value="Downside needs the factoring line (see Scenarios)")
cell(d.ws, f"B{d.r}", "Same figures in ₹ crore (at the exchange rate on Inputs)", bold=True, color=T["dark"])
mirror_inr(d.ws, f1 - 1, l1, 2, 5, d.r + 1, 2)
d.r += (l1 - f1 + 2) + 2
d.p("=\"Downside: 2029 EBITDA \"&TEXT(Annual!M" + str(A['eb']) + ",\"€#,##0\")&\", but cash falls to \"&TEXT(Annual!K" + str(A['low']) + ",\"€#,##0\")&\" in month \"&Annual!K" + str(A['lowm']) + "&\" without a factoring line (₹\"&TEXT(-Annual!K" + str(A['low']) + "*InpFX/10000000,\"0.00\")&\" Cr shortfall).\"", italic=True)

# ---- Benchmark
d = Doc("Benchmark", "Benchmark: Swedium Global's model", "Public data from business databases; Swedium's own site could not be opened. Jaswinder's inside knowledge adds to it.", [26, 70, 40])
d.table(["Item", "What public data shows", "Source"], [
    ["Legal entity", "Swedium Global Services AB, org. no. 556980-4064", "Syna"],
    ["Founded", "2014", "LeadIQ"],
    ["Location", "Kista / Solna, Stockholm", "Bloomberg LEI, Eulerpool"],
    ["Size", "About 20–50 staff, about 42 by one estimate", "Bouncewatch"],
    ["Revenue", "Estimated $1–10M, about $5M", "Autotouch, Prospeo"],
    ["Delivery", "Development centres in Sweden, Poland, Czech Republic and India; consultants mostly onsite at clients", "Company profiles"],
    ["Skills", "SAP, SQL, Azure Analysis Services, ASP.NET", "Company profiles"],
    ["Positioning", "“Systems engineering and solutions company” serving customers across Europe", "Company profiles"],
])
d.h("How the model makes money")
d.bullets([
    "Onsite consultants at client sites, billed by the hour or day: the main revenue, and it gives client trust and access.",
    "Offshore and nearshore teams in India, Poland and Czechia doing development and support: lifts margin and lets the firm price below local consultancies.",
    "Deep, narrow skills (SAP and the Microsoft data stack) instead of general IT: keeps it on large clients' preferred-supplier lists.",
    "Small overhead: a country office for sales and contracts, with delivery spread across low-cost sites.",
])
d.gap()
d.h("Inside knowledge and what we change")
d.p("Jaswinder worked at Swedium for several years as Director Engineering, building its embedded business. The plan can draw on how Swedium actually priced, staffed and sold, beyond what public data shows.")
d.p("We copy: the onsite-plus-offshore mix, a narrow skills focus, and a light local office. We change: Germany has stricter staff-leasing law (AÜG), so the GmbH needs a licence or must sell defined work packages; German clients expect German-speaking account managers, so Rajesh fronts every account.")

# ---- Company & founders
d = Doc("Company", "Company, founders and legal setup", "Frankfurt GmbH signs every German contract; an Indian subsidiary in Jaswinder's Delhi office does the work.", [26, 74, 44])
d.h("Founders")
d.table(["Founder", "Background", "Role in the company"], [
    ["Rajesh Bhardwaj", "26+ years; SAP data management and S/4HANA delivery. Global Executive Partner at NTT DATA (300+ FTE rollout); Partner at Syniti DACH; IBM, Deloitte, Infosys Consulting; 12 years at SAP Walldorf. Clients include Roche, Novartis, Sanofi, Siemens Healthineers, BMW, Covestro, Bayer. German citizen.", "Managing Director; sells and leads the SAP data practice; contracts, AÜG licence, finance"],
    ["Jaswinder Singh", "21+ years in semiconductor, smart energy and healthcare products. Led 55+ engineers on bring-up software for NXP's digital networking SoCs; VP Engineering at PureSoftware (5G radio unit on NXP silicon); Director Engineering at Swedium Global, building its embedded business; teams of 60–90.", "Delivery Head and co-founder; leads the embedded practice and the Delhi delivery centre; hiring and delivery quality"],
])
d.p("Together they cover both halves of the model: Rajesh brings SAP buyers in Germany, and Jaswinder knows how Swedium itself sold and delivered embedded work.", italic=True)
d.gap()
d.h("Legal and setup steps")
f1, l1 = d.table(["Step", "Detail", "Status"], [
    ["GmbH", "€25,000 share capital (at least €12,500 paid in), notarised and entered in the Handelsregister. Suggested 50/50 with a shareholders' agreement on vesting, deadlock, non-compete and exit. Frankfurt virtual office (€100–300 a month).", "Not started"],
    ["Delhi company", "Indian private limited company, 99%+ owned by the GmbH (one nominee shareholder), in Jaswinder's office: 10–15 seats in year 1; larger floor or managed office past 25 people (month 15–18).", "Not started"],
    ["Intercompany agreement", "Delhi invoices the GmbH at cost plus 12–15%: defensible transfer pricing; export-of-services (zero-rated GST under LUT; confirm with a CA).", "Not started"],
    ["AÜG licence", "Arbeitnehmerüberlassung licence from the Federal Employment Agency, needed to lend employed consultants. Offshore pods are sold as service contracts, not staff leasing.", "Not started"],
    ["Partner contracts", "Framework subcontracts with 3–5 small German consultancies; their consultants work on our projects under their own AÜG licence or as defined work packages.", "Not started"],
    ["Data protection", "GDPR data-processing agreements with clients, EU standard contractual clauses GmbH–Delhi, ISO 27001 for Delhi in year 2.", "Not started"],
    ["Insurance", "Professional indemnity (Vermögensschadenhaftpflicht), general and cyber liability.", "Not started"],
    ["Tax and accounts", "German Steuerberater and Indian chartered accountant from month 1; about 30% German corporate plus trade tax.", "Not started"],
], inputs=[4])
status_col(d.ws, f"D{f1}:D{l1}")

# ---- Market
d = Doc("Market", "Market: German IT services demand, rates and talent", "German IT services are a €54B market; taking 0.01% of it (€5M) by 2029 is the plan's whole target.", [40, 34, 34, 36])
d.table(["Indicator", "Value", "Source", ""], [
    ["German IT and telecom market, 2026", "€246.4B, +4.1%", "Bitkom, July 2026", ""],
    ["IT services, 2026", "about €54B, +3.1%", "Bitkom", ""],
    ["Unfilled IT jobs", "79,000 (149,000 in 2023)", "Bitkom, Sept 2026", ""],
    ["SAP freelancer day rate", "€700–1,200; median €880", "Consultingheads, Fratch", ""],
    ["S/4HANA FI/CO/MM, mid–senior", "€1,100–1,400 a day", "Frelani Q2 2026", ""],
    ["SAP consultant salary, Frankfurt", "€55,000–110,000", "Nova Search", ""],
    ["EU Blue Card minimum (IT)", "€45,934 in 2026; €48,109 from 2027", "Federal Foreign Office, Vialto", ""],
    ["Embedded freelancer rate, Germany", "about $78–95 an hour", "contractrates.fyi", ""],
    ["DACH IT freelancer average", "€103 an hour", "freelancermap 2026", ""],
])
d.h("Demand drivers")
d.bullets([
    "SAP ECC end of mainstream support (2027) forces thousands of Mittelstand firms into S/4HANA projects through 2030.",
    "Skills gap: 76% of firms expect the shortage to worsen; 47% cite missing German language skills, which favours vendors with German-speaking front staff.",
    "Cost pressure: a buyer's market with flat rates, so clients want India pricing with a German contract partner.",
    "India links: 42% of German companies plan India capability centres by 2030 (vendor claim, GlobalDeal).",
])
d.gap()
d.h("Target clients by service line")
d.table(["Service line", "Who buys", "Where", "Typical first deal"], [
    ["SAP data management", "IT and data heads at pharma, chemicals and industrial firms (500–20,000 staff) moving to S/4HANA; SAP partners short of data people", "Hesse, Baden-Württemberg, Bavaria, NRW, Basel region", "2–5 consultants for a migration wave, or a 2-week data-readiness assessment"],
    ["Embedded and semiconductor software", "Engineering heads at chip makers, automotive tier-1s, industrial electronics and telecom equipment firms", "Munich, Stuttgart, Dresden (Silicon Saxony), Nuremberg", "A 3–6 engineer pod for BSP, drivers or test automation"],
])
d.p("A Delhi pod at €28–32 an hour is 60–70% cheaper than German freelancers.", italic=True)

# ---- FTA
d = Doc("EU_India_FTA", "EU–India Free Trade Agreement: what it changes and how to use it", "Concluded 27 Jan 2026, signed 16 Dec 2026; provisional application expected in 2027 (European Commission, PIB India).", [44, 46, 50])
d.p("The agreement helps mainly by making our model safer and easier to explain to German buyers. It does not by itself cut costs or remove GDPR paperwork.", bold=True, color=T["dark"])
d.table(["What the agreement does", "Effect on our business", "How we use it"], [
    ["Binding EU commitments in 144 services subsectors, including IT/ITeS and professional services", "EU market access for Indian IT services is locked in by treaty", "Sales message: “treaty-backed India delivery”; reassures procurement and risk teams"],
    ["Mobility rules for business visitors, intra-corporate transferees, contractual service suppliers (37 sectors) and independent professionals (17 sectors, incl. computer services)", "Clearer, faster routes for Delhi engineers to visit clients for kick-offs, workshops and go-lives", "Plan 1–2 week onsite trips at each project start; budget travel in the price"],
    ["Mobility MoU and an EU Legal Gateway Office pilot in India", "Easier skilled-worker moves", "Move top Delhi performers to Germany on an EU Blue Card from year 2"],
    ["Framework for social security agreements with all member states", "Germany already has one with India: postings up to 48 months stay in Indian social security with a certificate of coverage", "Post Delhi staff without paying German pension contributions twice; get the EPFO certificate first"],
    ["Lower tariffs on goods, including electronics and machinery", "German chip, automotive and industrial firms invest more in India", "Embedded line: offer “India engineering partner” to German firms expanding Indian production"],
    ["No GDPR adequacy decision for India", "SAP data work often touches personal data (customer, vendor, employee masters)", "Standard contractual clauses, data masking, work on client systems via VPN, ISO 27001 by year 2"],
])
d.p("What it does not do: no visa-free work in Germany, no quotas we can count on, and no change to German AÜG rules. Check exact durations per mobility category in the final legal text before promising travel dates.", italic=True)
d.gap()
d.h("Actions")
f1, l1 = d.table(["Action", "Owner", "Status"], [
    ["Put “EU–India FTA-ready delivery” in the pitch deck and website once provisional application starts", "Marketing", "Not started"],
    ["Join the Indo-German Chamber of Commerce and attend its FTA briefings (also yields leads)", "Rajesh", "Not started"],
    ["Get a one-page guide from a German immigration lawyer on which FTA category fits each trip type", "Rajesh", "Not started"],
    ["Register the Delhi entity with EPFO for certificates of coverage before the first posting", "Jaswinder", "Not started"],
], inputs=[3, 4])
status_col(d.ws, f"D{f1}:D{l1}")

# ---- Competitors
d = Doc("Competitors", "Competitor study: 10 small players", "Headcounts are third-party estimates and vary by source.", [5, 24, 28, 11, 14, 40, 40])
d.table(["#", "Firm", "HQ / delivery", "Founded", "Staff (est.)", "Focus and model", "What to learn"], [
    [1, "Swedium Global Services", "Stockholm / India, Poland, Czechia", "2014", "20–50", "SAP and Microsoft; onsite consultants plus offshore", "The model we copy: onsite trust, offshore margin"],
    [2, "Gislen Software", "Falkenberg (SE), UK / Chennai", "1994", "50–200", "Swedish-owned Indian dev centre; dedicated teams for Nordics, UK, US", "30 years at under 200 staff: steady, founder-led, slow growth"],
    [3, "Opsio", "Karlstad (SE) / Bangalore, Chennai, Gurgaon, Pune", "2018", "55+ certified", "AWS, Azure and GCP managed services, 24/7 from India", "Recurring managed-service revenue; partner tiers as proof"],
    [4, "consiness", "Germany / Pune", "India arm 2022", "India ~4 (2023)", "German SAP consultancy that added an India sister company", "Start India small with senior SAP people; German brand fronts it"],
    [5, "nearshorefriends", "Munich / Sofia, Funchal, Kyiv", "2016", "21–250", "About 80% staff augmentation, 10% EOR, 10% recruiting; formerly Evolvice", "A German GmbH can sell offshore staff at scale"],
    [6, "Majori", "Berlin", "2020", "50–249", "IT staff augmentation and staffing", "Fast growth from pure staffing; low differentiation"],
    [7, "Insivio IT", "Flörsheim am Main (Frankfurt area)", "2022", "2–9", "Staff augmentation plus web development, IT recruiting", "Our likely start point; most firms never leave this size"],
    [8, "Appsierra", "Noida (India), US/UK entities", "2015", "50–500", "Engineering, QA and AI pods for German clients, no German office; own ATS; ISO 27001", "Remote-only selling caps trust; a German MD is our edge"],
    [9, "Next Ventures", "DACH", "n/a", "n/a", "SAP, data and cloud talent for DACH", "SAP recruiting margin is a side income line"],
    [10, "Nagarro (growth reference)", "Munich / Gurgaon", "1996", "~18,000", "Started as a small Indo-German shop; bootstrapped ~30% a year; listed 2020", "The ceiling of the model: German front, Indian engine"],
], fmts={2: "0"})
d.h("Lifecycle seen across these firms")
d.table(["Stage", "Size and years", "What happens", "", "", "Examples", ""], [
    ["Start", "0–10 staff, years 0–2", "Founder sells, 1–3 anchor clients, mostly freelancers and placed consultants", "", "", "Insivio, early consiness India", ""],
    ["Proof", "10–50, years 2–5", "A named skill (SAP or cloud), first offshore team, partner badges, preferred-supplier status", "", "", "Swedium, Opsio", ""],
    ["Scale", "50–250, years 5–10", "Hired salespeople, second delivery site, managed services or fixed-price work", "", "", "nearshorefriends, Majori, Appsierra", ""],
    ["Exit or plateau", "any", "Sale to a larger integrator or a long plateau", "", "", "MHP to TCS; Gislen", ""],
])
d.h("How they win, and our position")
d.p("They win through partner directories (SAP, Microsoft, AWS), Clutch-type listings, recruiter and framework lists at large clients, founders' networks and LinkedIn outreach. Few have both a German-resident MD and an Indian delivery centre the founders run themselves: that pairing is our position.")
d.p("Larger alternatives: big integrators (TCS, Infosys, HCL, Tech Mahindra) ignore €100–500k deals; freelancer platforms and brokers (Gulp, Hays, Freelancermap, Fratch) take no delivery responsibility.")
d.p("Positioning: For German companies moving to S/4HANA or building embedded products who need experienced people fast, we are the German-contracted delivery partner with a Delhi engineering centre, led by founders who have done this work for 20+ years, unlike freelancer brokers or large integrators.", bold=True, color=T["dark"])

# ---- Services
d = Doc("Services", "Services, pricing and delivery model", "We sell only what the founders have delivered themselves. Each line has an entry offer, a main team offer and a recurring offer. ₹ in offer prices at ₹100 per €.", [36, 60, 18, 34, 34])
d.h("Line 1: SAP data management (led by Rajesh)")
d.table(["Offer", "Scope", "Duration", "Price"], [
    ["S/4HANA data-readiness assessment (entry)", "Data quality profiling of material, customer, vendor and finance masters; migration risk report; effort estimate", "2–3 weeks", "€15–25k fixed (₹15–25 L)"],
    ["Data migration factory", "Extraction, cleansing, mapping, load and reconciliation per wave (SAP Migration Cockpit, Syniti, SAP Data Services)", "3–18 months", "Delhi pod at €32/h (₹3,200/h) + Rajesh or partner lead onsite"],
    ["MDG implementation and governance", "SAP MDG set-up, data ownership model, workflows, data quality rules", "4–9 months", "T&M or fixed price with 15–20% contingency"],
    ["Cut-over and go-live support", "Mock loads, cut-over plan, hypercare", "4–8 weeks per wave", "T&M, onsite lead"],
    ["Data AMS (recurring)", "Master data maintenance, quality monitoring, small changes", "12-month retainer", "from €8k a month (₹8 L)"],
])
d.h("Line 2: Embedded and semiconductor software (led by Jaswinder)")
d.table(["Offer", "Scope", "Duration", "Price"], [
    ["Platform bring-up sprint (entry)", "Board bring-up, bootloader and Linux BSP for a new SoC or board; Yocto build", "3–4 weeks", "€20–30k fixed (₹20–30 L)"],
    ["Dedicated embedded pod", "Drivers (Ethernet, USB, flash), kernel and middleware, DPDK/ODP datapath, RTOS work", "6–24 months", "€28/h (₹2,800/h) per engineer, lead included"],
    ["Networking and 5G software", "Datapath, radio unit and router software on NXP and similar silicon", "project", "T&M or milestones"],
    ["Test automation lab (recurring)", "Automated regression for firmware, Wi-Fi routers, web services and apps", "monthly", "from €10k a month (₹10 L)"],
    ["Long-term maintenance (recurring)", "BSP upgrades, security patches, Yocto version moves", "yearly contract", "retainer"],
])
d.h("Rate card (live from the Roles sheet)")
rows = []
for i in range(5):
    rk = R0 + i
    rows.append([f"=Roles!B{rk}", f"=Roles!C{rk}", f"=Roles!G{rk}", f'=TEXT(Roles!F{rk},"€#,##0")&" a month · "&TEXT(Roles!L{rk},"0.00")&"x break-even"'])
for i, row in enumerate(rows):
    rk = R0 + i
    row.append(f'="₹"&TEXT(Roles!G{rk}*InpFX,"#,##0")&"/h · cost ₹"&TEXT(Roles!F{rk}*InpFX/100000,"0.00")&" L a month"')
f1, l1 = d.table(["Role", "Where", "Rate (€/h)", "Loaded cost and multiple", "In ₹ (rate and cost)"], rows, fmts={4: "€#,##0.00"})
d.p("Delhi costs assume salaries of €1,200–1,400 a month (about ₹12–16 lakh a year at ₹100 per euro) plus 25–30% for benefits, equipment and office. Market data: SAP consultants in New Delhi earn about ₹11.6–13.3 lakh (upGrad / AmbitionBox); embedded developers with 4–6 years in Gurgaon report ₹13–16 lakh (Glassdoor).", italic=True)
d.h("What we do not sell")
d.p("General app development, Microsoft or cloud projects, or staff for skills the founders cannot judge. A narrow offer is easier to explain, price and deliver well.")
d.h("When a client needs local talent")
d.p("Some roles must be onsite, German-speaking, or held by an EU resident, or a client refuses offshore access. We then use a partner consultancy's German consultant on our contract, keep about 18% margin, and add a Delhi pod behind them where the client allows it. This keeps us in the account until offshore work becomes possible.")
d.h("Delivery model")
d.p("Every account has a German-speaking owner (Rajesh, later the account manager), a lead (Rajesh for SAP data, a Delhi delivery lead for embedded), and a Delhi pod working German core hours (India is 3.5–4.5 hours ahead). Delhi engineers travel for 1–2 weeks at project start and go-live. Quality rests on named, stable team members, weekly client reports and ISO 27001 from year 2.")

# ---- Go-to-market
d = Doc("GoToMarket", "Go-to-market and sales plan", "Year 1 wins 2–3 anchor clients through the founders' networks while a three-person growth team builds a steady flow of meetings.", [30, 12, 14, 14, 50, 46])
d.h("Growth team (all from month 1)")
d.table(["Role", "Where", "Time", "Cost", "Does", "Targets"], [
    ["Marketing manager (part-time, freelance or Werkstudent)", "Germany", "15–20 h a week", '=TEXT(Roles!F13,"€#,##0")&" (₹"&TEXT(Roles!F13*InpFX/100000,"0.0")&" L)"', "German website and case studies, LinkedIn content in German, events (DSAG, embedded world, IHK), partner consultancy outreach, German proposals", "2 case studies a quarter; 4 events a year; 5 partner consultancies signed by month 12"],
    ["Digital marketing executive (1–3 years)", "Delhi", "full-time", '=TEXT(Roles!F14,"€#,##0")&" (₹"&TEXT(Roles!F14*InpFX/100000,"0.0")&" L)"', "Target lists (Sales Navigator, Apollo), LinkedIn and email sequences, SEO and Google Ads, books meetings for Rajesh and Jaswinder, keeps the CRM clean", "400 contacts a month; 8–12 meetings a month by month 6; 4 qualified leads a month in Y1, 11 in Y2"],
    ["HR and talent acquisition", "Delhi", "full-time", '=TEXT(Roles!F15,"€#,##0")&" (₹"&TEXT(Roles!F15*InpFX/100000,"0.0")&" L)"', "Sources profiles on Naukri, LinkedIn and referrals; screens; shares CVs within 48 hours; schedules client interviews; makes offers; onboarding and checks", "Bench of 30 pre-screened profiles by month 3; CV in under 48 hours; offer acceptance over 70%"],
], fmts={5: EUR})
d.p("A second HR person joins in month 13 and a third in month 25. A second digital marketing executive and a full-time German account manager join in month 19, when Rajesh's selling time runs out.", italic=True)
d.h("Lead funnel needed (live: base case)")
rows = []
for y in (1, 2, 3):
    cc = CL(2 + y)
    rows.append([f"{2026+y}", f"=Annual!{cc}{A['newrev']}", f"=Annual!{cc}{A['deals']}", f"=Annual!{cc}{A['opps']}", f"=Annual!{cc}{A['leads']}", f"=Annual!{cc}{A['lpm']}"])
d.table(["Year", "Revenue from new clients", "Deals to win", "Opportunities", "Qualified leads", "Leads a month"], rows, fmts={3: EUR, 4: "0", 5: "0", 6: "0", 7: "0"})
d.h("Channels, ranked")
d.table(["Channel", "", "", "", "How", "Year 1 → Year 3 target"], [
    ["Founder networks", "", "", "", "Rajesh: former SAP, IBM, Syniti, NTT DATA colleagues and pharma and industrial clients. Jaswinder: NXP, PureSoftware and Swedium contacts and their customers", "2 anchor clients → 25% of revenue"],
    ["German partner consultancies", "", "", "", "Small SAP and embedded boutiques (5–50 staff) lacking bench strength: they bring us offshore work, we bring them onsite roles", "5 partners → 12 partners; 25% of revenue"],
    ["Outbound by the Delhi executive", "", "", "", "LinkedIn and email to IT, data and engineering heads at target accounts, in German", "400 → 800 contacts a month"],
    ["SAP ecosystem", "", "", "", "SAP PartnerEdge, SAP partners needing data-migration capacity, Syniti partner network", "1 → 3 subcontracts"],
    ["Semiconductor ecosystem", "", "", "", "NXP and other silicon vendors' partner programmes; Linaro, Yocto, embedded world", "1 → 3 vendor referrals"],
    ["Events and chambers", "", "", "", "DSAG, embedded world, Indo-German Chamber of Commerce, IHK", "4 → 10 events"],
    ["Brokers and frameworks", "", "", "", "Hays, Gulp, Solcom, Freelancermap for single roles; procurement lists at large clients", "3 → 10 frameworks"],
])
d.h("Sales process")
d.p("Meeting booked by the Delhi executive → discovery call with Rajesh or Jaswinder → 2–3 matched CVs from HR within 48 hours → client interviews set up by HR → entry offer (assessment or bring-up sprint) or 2-week trial → framework contract → pod grows. Revenue usually starts 2–4 months after the first meeting.")
d.p("Brand promise: “German contract, German contact, Delhi engineering.”", bold=True, color=T["dark"])
d.h("Partner consultancy model")
d.p("A simple framework with each partner: referral fees (5–10% of first-year revenue both ways), subcontract rates, non-solicitation of each other's staff and clients, and who holds the client contract. The partner supplies German consultants when a role needs local talent; we supply Delhi pods the partner can sell under its own name or ours.")

# ---- Operations
d = Doc("Operations", "Operations, people and compliance", "About 80% of the team sits in the Delhi office. Engineers are hired against signed or near-certain work.", [44, 12, 12, 12, 12, 52])
d.h("Year-end headcount (live: base case)")
rows = []
for i in range(NR):
    hr = ROWS["hc0"] + i
    rows.append([f"=Roles!B{R0+i}", f"=Roles!C{R0+i}"] + [f"=INDEX(Model_Base!$E${hr}:$AN${hr},1,{y*12})" for y in (1, 2, 3)] + [""])
f1, l1 = d.table(["Role", "Where", "2027", "2028", "2029", "Note"], rows, fmts={4: "0", 5: "0", 6: "0"})
total_row(d.ws, l1 + 1, 2, 7, T, label="Total", sum_cols=(4, 5, 6), data_first=f1, data_last=l1, fmt="0")
d.r = l1 + 3
d.p("Pyramid per pod: 1 delivery lead to 8–10 engineers, about 1 senior : 2 mid : 1 junior. Juniors join from year 2. Partner consultants are counted here but are not on payroll.", italic=True)
d.h("Hiring process run by the Delhi HR person")
d.bullets([
    "Rajesh or Jaswinder confirms a client need (role, skills, start date, onsite or offshore).",
    "HR sends 2–3 profiles within 48 hours from the pre-screened bench or fresh sourcing (Naukri, LinkedIn, referrals with a ₹25–50k bonus).",
    "Technical screen by Rajesh (SAP data) or Jaswinder or a delivery lead (embedded).",
    "HR books the client interview and collects feedback the same day.",
    "Offer within 24 hours of client approval; Indian notice periods are often 30–90 days, so HR keeps 2–3 'ready to join' candidates per skill.",
    "Onboarding: background check, laptop, VPN, ISO 27001 and GDPR training, client induction.",
])
d.gap()
d.h("Office and path to Germany")
d.p("Jaswinder's Delhi office hosts the team from day one, keeping year-1 rent to about €1,200 a month including the Frankfurt virtual office; a managed office is budgeted from month 18. Strong performers move to client sites on an EU Blue Card from year 2 (€48,109 IT salary threshold in 2027). Short trips use the FTA business categories and the India–Germany social security certificate.")
d.h("Compliance checklist")
f1, l1 = d.table(["Item", "", "", "", "Owner", "Status"], [
    ["AÜG licence before the first staffing deal; equal pay after 9 months and an 18-month cap per client assignment", "", "", "", "Rajesh", "Not started"],
    ["Partner consultancy contracts checked for AÜG and bogus self-employment risk", "", "", "", "Rajesh", "Not started"],
    ["GDPR: data-processing agreements, standard contractual clauses for Delhi, data masking for SAP personal data, ISO 27001 in year 2", "", "", "", "Jaswinder", "Not started"],
    ["Transfer-pricing file for GmbH–Delhi services; GST export treatment in India", "", "", "", "Both", "Not started"],
    ["Indian labour compliance: PF, ESI, gratuity, Shops and Establishments registration in Delhi", "", "", "", "Jaswinder", "Not started"],
    ["Certificate of coverage from EPFO before posting anyone to Germany", "", "", "", "Jaswinder", "Not started"],
], inputs=[6, 7])
for rr in range(f1, l1 + 1):
    d.ws.merge_cells(f"B{rr}:E{rr}")
status_col(d.ws, f"G{f1}:G{l1}")
d.h("Systems")
d.p("HubSpot (CRM and email sequences), LinkedIn Sales Navigator and Apollo (lead lists), Zoho Recruit or similar (applicant tracking), Personio (Germany) and an Indian payroll tool, DATEV through the Steuerberater, Jira and Confluence, Microsoft 365.")

# ---- Risks
d = Doc("Risks", "Risks", "Score = likelihood × impact (H=3, M=2, L=1). Change H/M/L with the dropdowns.", [44, 11, 11, 9, 36, 52])
f1, l1 = d.table(["Risk", "Likelihood", "Impact", "Score", "Early warning", "Mitigation"], [
    ["Rajesh overloaded (selling, leading SAP work, running the GmbH)", "H", "H", None, "Billable share above 40% or fewer than 6 sales meetings a week", "Cap billable time at 35%; delivery leads take day-to-day work; account manager from month 19"],
    ["Founders' current employment (notice, non-compete, client conflicts)", "M", "H", None, "Contract clauses unclear at launch", "Legal review before founding; no approaches to current employers' clients during restricted periods"],
    ["Cash squeeze from receivables", "M", "H", None, "Cash below 2 months of payroll", "Factoring line ready by month 6; hire against signed orders only"],
    ["Client concentration (high in Y1)", "H", "H", None, "Top client over 25% of revenue", "8+ active clients by month 24; partner consultancy channel"],
    ["Low margin from partner consultants", "M", "M", None, "Partner share above 35% of revenue", "Add a Delhi pod behind each partner consultant; cap partner share"],
    ["AÜG or bogus self-employment breach", "M", "H", None, "A client manages our staff directly without a contract", "AÜG licence, clear service contracts, status checks; labour lawyer review"],
    ["GDPR objections to India access", "M", "M", None, "Client security team blocks offshore access", "Standard contractual clauses, data masking, client VDI and VPN, ISO 27001"],
    ["Delhi attrition and salary inflation", "M", "M", None, "Attrition over 15% a year", "Germany path (Blue Card), certifications, 7% yearly raises in the model"],
    ["FTA benefits slower than expected", "M", "L", None, "Provisional application delayed beyond 2027", "The plan does not depend on it; Blue Card and social security routes still work"],
    ["AI cuts demand for routine work", "M", "M", None, "Clients ask for lower rates", "Use AI tools in data cleansing and test automation; sell outcomes and retainers"],
], inputs=[3, 4])
for rr in range(f1, l1 + 1):
    d.ws.cell(row=rr, column=5, value=f'=(4-MATCH(C{rr},Lists!$G$2:$G$4,0))*(4-MATCH(D{rr},Lists!$G$2:$G$4,0))').number_format = "0"
    for cc in (3, 4, 5):
        d.ws.cell(row=rr, column=cc).alignment = Alignment(horizontal="center", vertical="top")
add_list_validation(d.ws, f"C{f1}:D{l1}", "=Lists!$G$2:$G$4")
cf_heatmap(d.ws, f"E{f1}:E{l1}", T, reverse=True)

# ---- Milestones
d = Doc("Milestones", "Milestones and first 90 days", "Model figures are live from the base case; client and partner counts are targets.", [24, 14, 18, 14, 14, 20, 52])
d.h("Milestones")
rows = []
for m, cl, pa in [(6, "2–3", 3), (12, "4–5", 5), (24, "8–10", 8), (36, "15–18", 12)]:
    col = CL(MC0 + m - 1)
    rows.append([f'="Month {m} ("&TEXT(Model_Base!{col}{ROWS["date"]},"mmm yyyy")&")"', cl,
                 f"=Model_Base!{col}{ROWS['rev']}", f"=Model_Base!{col}{ROWS['hct']}", pa, f"=Model_Base!{col}{ROWS['eb']}", ""])
f1, l1 = d.table(["Milestone", "Clients", "Monthly revenue", "Headcount", "Partners signed", "Monthly EBITDA", "Note"], rows, fmts={4: EUR, 5: "0", 6: "0", 7: EUR})
d.ws.cell(row=f1, column=8, value="Break-even month")
d.ws.cell(row=f1 + 2, column=8, value="17% EBITDA for 2028")
d.ws.cell(row=f1 + 3, column=8, value="20% EBITDA for 2029")
for rr in range(f1, l1 + 1):
    note = d.ws.cell(row=rr, column=8).value
    d.ws.cell(row=rr, column=8).value = (f'="₹"&TEXT(D{rr}*InpFX/100000,"0.0")&" L revenue, "&IF(G{rr}<0,"-₹","₹")&TEXT(ABS(G{rr})*InpFX/100000,"0.0")&" L EBITDA a month"'
                                         + (f'&" · {note}"' if note else ""))
d.h("First 90 days")
f1, l1 = d.table(["When", "Action", "", "", "", "Owner", "Status"], [
    ["Week 1", "Legal review of founders' current employment contracts; sign shareholders' agreement; book notary", "", "", "", "Both", "Not started"],
    ["Week 2", "GmbH registered; Steuerberater appointed; apply for KfW loan; open German bank account", "", "", "", "Rajesh", "Not started"],
    ["Week 3", "Incorporate Delhi private limited at Jaswinder's office; Indian CA appointed; intercompany agreement drafted", "", "", "", "Jaswinder", "Not started"],
    ["Week 4", "Hire Delhi HR and digital marketing executive; contract part-time German marketer; apply for AÜG licence", "", "", "", "Both", "Not started"],
    ["Month 2", "German website with two service pages and founder profiles; HubSpot and Sales Navigator live; 400 target contacts loaded", "", "", "", "Marketing", "Not started"],
    ["Month 2", "Bench of 30 pre-screened SAP data and embedded profiles; first 3 partner consultancy meetings", "", "", "", "HR / Rajesh", "Not started"],
    ["Month 2", "20 meetings from the founders' networks; book DSAG and embedded world", "", "", "", "Both", "Not started"],
    ["Month 3", "First 2 Delhi engineers billing; first entry offer sold; factoring partner shortlisted", "", "", "", "Both", "Not started"],
], inputs=[7, 8])
for rr in range(f1, l1 + 1):
    d.ws.merge_cells(f"C{rr}:F{rr}")
status_col(d.ws, f"H{f1}:H{l1}")

# ---- KPIs
d = Doc("KPIs", "Monthly KPIs", "Type the actual each month in the cream column; the status turns green or red against the target.", [36, 16, 14, 12, 14, 14, 30])
f1, l1 = d.table(["KPI", "Target", "Target value", "Better if", "Owner", "Actual", "Status"], [
    ["Revenue (month)", "per model", f"=Model_Base!E{ROWS['rev']}", "Higher", "Rajesh", None, None],
    ["Billable utilization", "80–85%", 0.80, "Higher", "Jaswinder", None, None],
    ["Pipeline coverage of next quarter", "3x", 3, "Higher", "Rajesh", None, None],
    ["Meetings booked by the Delhi executive", "8–12 a month", 8, "Higher", "Digital marketing", None, None],
    ["CV turnaround (hours)", "under 48", 48, "Lower", "HR", None, None],
    ["DSO (days)", "45 or less", 45, "Lower", "Rajesh", None, None],
    ["Gross margin", "35%+", 0.35, "Higher", "Both", None, None],
    ["Partner share of revenue", "under 35%", 0.35, "Lower", "Rajesh", None, None],
    ["Attrition (annualised)", "under 15%", 0.15, "Lower", "Jaswinder", None, None],
], inputs=[7])
for k, rr in enumerate(range(f1, l1 + 1)):
    fmt = EUR if k == 0 else ("0%" if k in (1, 6, 7, 8) else "0")
    d.ws.cell(row=rr, column=4).number_format = fmt
    d.ws.cell(row=rr, column=7).number_format = fmt
    d.ws.cell(row=rr, column=8, value=f'=IF(G{rr}="","–",IF(IF(E{rr}="Higher",G{rr}>=D{rr},G{rr}<=D{rr}),"✔ On target","⚠ Off target"))')
d.ws.cell(row=f1, column=3, value="per model (month 1)")
d.ws.conditional_formatting.add(f"H{f1}:H{l1}", FormulaRule(formula=[f'LEFT(H{f1},1)="✔"'], font=Font(color=T["good"], bold=True)))
d.ws.conditional_formatting.add(f"H{f1}:H{l1}", FormulaRule(formula=[f'LEFT(H{f1},1)="⚠"'], font=Font(color=T["bad"], bold=True)))

# ---- Scorecard
d = Doc("Scorecard", "Viability scorecard", "Thresholds are the skill's rules of thumb. Numeric checks are live (base case unless stated); judgement checks have a Result dropdown.", [5, 30, 30, 36, 14, 44])
bc = lambda key, y: f"Annual!{CL(2+y)}{A[key]}"
rows = [
    [1, "Clear niche", "Founder-led, narrow offer", "Two lines, each led by a founder who has delivered it for 20+ years", "Pass", ""],
    [2, "Checkable advantage", "Buyers can verify it", "German MD, AÜG licence, ISO 27001 (Y2), founders' named client track records", "Pass", ""],
    [3, "Rate vs break-even", "≥2x offshore, ≥1.6x onsite", '="SAP "&TEXT(Roles!L7,"0.00")&"x · embedded "&TEXT(Roles!L8,"0.00")&"x · onsite "&TEXT(Roles!L10,"0.00")&"x"',
     '=IF(AND(Roles!L7>=2,Roles!L8>=2,Roles!L10>=1.6),"Pass","Watch")', "Partner pass-through 1.22x is by design"],
    [4, "Gross margin by Y2", "≥35% Pass, 30–35% Watch", f"={bc('gm', 2)}", f'=IF({bc("gm", 2)}>=0.35,"Pass",IF({bc("gm", 2)}>=0.3,"Watch","Fail"))', "Delhi pods behind partner seats lift it"],
    [5, "EBITDA margin Y3", "≥12%", f"={bc('ebm', 3)}", f'=IF({bc("ebm", 3)}>=0.12,"Pass",IF({bc("ebm", 3)}>=0.05,"Watch","Fail"))', ""],
    [6, "Billable utilization Y2–Y3", "70–85%", f"=AVERAGE({bc('ut', 2)},{bc('ut', 3)})", '=IF(AND(DROWX>=0.7,DROWX<=0.88),"Pass","Watch")', ""],
    [7, "Revenue per head Y3", "≥€45k (hybrid range ~$50–100k)", f"={bc('rph', 3)}", f'=IF({bc("rph", 3)}>=45000,"Pass","Watch")', ""],
    [8, "Pipeline achievable", "Leads a month reachable", f'=TEXT({bc("lpm", 3)},"0")&" qualified leads a month by Y3"', "Pass", "Against 800 contacts a month outbound plus partners"],
    [9, "Top client under 25% by Y2", "Concentration", "No data yet; 8–10 clients planned", "Watch", ""],
    [10, "Recurring revenue 40%+ by Y2", "≥40%", "=InpRepeat", '=IF(InpRepeat>=0.4,"Pass","Watch")', "Pods, retainers, long assignments"],
    [11, "Cash never below zero in downside", "Lowest downside cash ≥ 0", f"=Annual!K{A['low']}", f'=IF(Annual!K{A["low"]}>=0,"Pass",IF(InpFactoringSigned="Yes",IF(Annual!K{A["reserve"]}<=InpFactoring,"Pass","Fail"),"Watch"))', "Watch until the factoring line is signed (Inputs)"],
    [12, "DSO 60 days or less", "≤60", "=InpDSO", '=IF(InpDSO<=60,"Pass","Fail")', ""],
    ["–", "Founder capacity", "Not overloaded", "Rajesh sells, leads SAP delivery and runs the GmbH", "Watch", ""],
]
f1, l1 = d.table(["#", "Check", "Threshold", "Actual", "Result", "Note"], rows)
for k, rr in enumerate(range(f1, l1 + 1)):
    c = d.ws.cell(row=rr, column=6)
    if isinstance(c.value, str) and "DROWX" in c.value:
        c.value = c.value.replace("DROWX", "E" + str(rr))
    d.ws.cell(row=rr, column=6).alignment = Alignment(horizontal="center", vertical="top")
    if not (isinstance(c.value, str) and c.value.startswith("=")):
        c.fill = fill(T["input"]); c.font = Font(name=F, color="1F4E9E")
        add_list_validation(d.ws, f"F{rr}", "=Lists!$H$2:$H$4")
fmt_actual = {f1 + 3: PCT, f1 + 4: PCT, f1 + 5: "0%", f1 + 6: EUR, f1 + 9: "0%", f1 + 10: EUR, f1 + 11: "0"}
for rr, fm in fmt_actual.items():
    d.ws.cell(row=rr, column=5).number_format = fm
cf_status(d.ws, f"F{f1}:F{l1}", {"Pass": "good", "Watch": "warn", "Fail": "bad"}, T)
vr = l1 + 2
d.ws.merge_cells(f"B{vr}:G{vr}")
c = cell(d.ws, f"B{vr}", f'=IF(COUNTIF(F{f1}:F{l1},"Fail")>=3,"Rethink",IF(COUNTIF(F{f1}:F{l1},"Fail")>=1,"Fix first","Go"))&IF(COUNTIF(F{f1}:F{l1},"Watch")>0,", with "&COUNTIF(F{f1}:F{l1},"Watch")&" checks on Watch","")&IF(InpFactoringSigned="Yes","",": sign the factoring line before month 6")',
         bold=True, size=13, color=T["dark"])
nm("Verdict", f"Scorecard!$B${vr}")
d.r = vr + 2
d.h("Three changes that improve the plan most")
d.bullets([
    "Sign a factoring line of up to €500k before month 6. This removes the only possible Fail.",
    "Put Delhi pods behind partner consultants so partner revenue (18% margin) stays under 35% of the total and gross margin climbs above 35%.",
    "Protect Rajesh's selling time: cap his billable work at 35%, promote the first delivery lead to run SAP data delivery, and bring the account manager forward if pipeline exceeds plan.",
])

# ---- Sources and open items
d = Doc("Sources", "Sources and open items", "Sources as of 2026-12-18. Figures came from search results; several sites could not be opened from the build environment.", [40, 60, 16, 16])
d.h("Sources")
d.table(["Topic", "Source", "", ""], [
    ["German IT market and skills gap", "Bitkom market forecast (Jul 2026); Bitkom IT skills shortage (Sep 2026)", "", ""],
    ["Blue Card", "Federal Foreign Office; Vialto (2027 threshold)", "", ""],
    ["AÜG", "IHK guidance on Arbeitnehmerüberlassung", "", ""],
    ["SAP and freelance rates", "Consultingheads, Fratch, Frelani Q2 2026, freelancermap 2026, contractrates.fyi", "", ""],
    ["Salaries", "Nova Search (Frankfurt); upGrad / AmbitionBox (Delhi SAP); Glassdoor (Gurgaon embedded)", "", ""],
    ["Competitors", "Prospeo (Swedium), Clutch (Gislen), Opsio, consiness, nearshorefriends, Appsierra, Nagarro", "", ""],
    ["EU–India FTA", "European Commission (signing); PIB India (conclusion); Indian commerce ministry (services and mobility); CMS legal update; Tribune (data adequacy)", "", ""],
    ["Social security", "German Embassy New Delhi: India–Germany social security agreement", "", ""],
    ["Founders", "LinkedIn profiles as shared by Jaswinder", "", ""],
])
d.h("Open items")
f1, l1 = d.table(["Item", "Detail", "Owner", "Status"], [
    ["Founders' current contracts", "Check Rajesh's NTT DATA notice period and non-compete, and Jaswinder's current commitments", "Both", "Not started"],
    ["Swedium facts", "Confirm Swedium's services and clients from Jaswinder's own experience there", "Jaswinder", "Not started"],
    ["Company name and seat", "Choose the name; confirm Frankfurt as German seat", "Both", "Not started"],
    ["Real Delhi salaries", "Real offers for the first 5 hires, to replace the model's assumptions on Roles", "Jaswinder", "Not started"],
    ["FTA mobility durations", "Exact durations from the final legal text, once published", "Rajesh", "Not started"],
    ["Partner shortlist", "Shortlist 10 German partner consultancies (SAP data and embedded)", "Rajesh", "Not started"],
    ["Legal and tax review", "Lawyer review of AÜG, partner contracts and posting rules; Steuerberater and CA review of tax, transfer pricing and GST", "Both", "Not started"],
], inputs=[4, 5])
status_col(d.ws, f"E{f1}:E{l1}")

# ===========================================================================
# README, order, finish
# ===========================================================================
SHEETS = [
    ("Dashboard", "KPI tiles, status sentence and charts; pick Base / Upside / Downside at the top"),
    ("Summary", "Headline, executive summary and base-case table"),
    ("Inputs", "General assumptions, overheads, funnel, funding and scenario levers (cream cells)"),
    ("Roles", "Cost, rate, utilization and revenue line for each of the 11 roles; live break-even multiples"),
    ("Hiring", "New hires per role per month (base timing)"),
    ("Model_Base", "36-month model, Base scenario: hires, headcount, hours, revenue, costs, P&L and cash"),
    ("Model_Upside", "Same model with Upside levers"),
    ("Model_Downside", "Same model with Downside levers"),
    ("Monthly", "Readable monthly view and cash for all scenarios"),
    ("Annual", "Year totals for all three scenarios, pipeline needed, funding reserve"),
    ("Scenarios", "Side-by-side comparison of the three scenarios"),
    ("Benchmark", "Swedium Global's model and what we copy"),
    ("Company", "Founders and legal setup steps (with status)"),
    ("Market", "German market data, demand drivers and target clients"),
    ("EU_India_FTA", "What the EU–India FTA changes and how we use it"),
    ("Competitors", "10 small competitors, lifecycle and our position"),
    ("Services", "Offers per service line, live rate card, delivery model"),
    ("GoToMarket", "Growth team, live lead funnel, channels, sales process"),
    ("Operations", "Live headcount, hiring process, compliance checklist, systems"),
    ("Risks", "Risk register with likelihood × impact heatmap"),
    ("Milestones", "Milestones (live) and the first 90 days with status"),
    ("KPIs", "Monthly KPI tracker against targets"),
    ("Scorecard", "12-check viability scorecard and live verdict"),
    ("Sources", "Sources and open items"),
    ("Lists", "Dropdown values"),
]
readme_sheet(wb, "Germany IT services venture: business plan workbook",
             "Full 3-year business plan (2027–2029) for a German GmbH with a Delhi delivery centre, rebuilt from plan v1.2 as a live-formula model. "
             "Every financial number is calculated from the Inputs, Roles and Hiring sheets, for Base, Upside and Downside at once.",
             ["Open the Dashboard and pick a scenario in the cream cell at the top.",
              "Change assumptions only in cream cells on Inputs, Roles and Hiring; everything else recalculates.",
              "Compare scenarios on Scenarios and Annual; read the monthly detail on Monthly or the Model sheets.",
              "Track progress with the Status dropdowns (Company, EU_India_FTA, Operations, Milestones, Sources) and the KPIs sheet.",
              "Set 'Factoring line signed?' on Inputs to Yes once signed: the scorecard verdict updates.",
              "₹ figures sit next to € figures and use the exchange rate on Inputs (default ₹100 per €). L = lakh, Cr = crore."],
             T, version="v1.1 (plan v1.2)", date="18 Dec 2026", sheets=SHEETS)
rm = wb["README"]
rr = rm.max_row + 2
rm.cell(row=rr, column=2, value="Changelog").font = Font(bold=True, color=T["dark"])
rm.cell(row=rr + 2, column=2, value="v1.1")
rm.cell(row=rr + 2, column=3, value="Added ₹ next to € across Inputs, Roles, Dashboard, Monthly, Annual, Scenarios, Summary, Services, GoToMarket and Milestones, all driven by the exchange rate on Inputs.")
rm.cell(row=rr + 2, column=3).alignment = Alignment(wrap_text=True, vertical="top")
rm.row_dimensions[rr + 2].height = 30
rm.cell(row=rr + 1, column=2, value="v1.0")
rm.cell(row=rr + 1, column=3, value="First workbook version of business plan v1.2. Reproduces the plan's model (services_model.py) with live formulas; adds three side-by-side scenarios, a funding-reserve rule and status trackers.")
rm.cell(row=rr + 1, column=3).alignment = Alignment(wrap_text=True)
rm.row_dimensions[rr + 1].height = 44
rm.cell(row=rr + 1, column=2).alignment = Alignment(vertical="top")
rm.cell(row=rr + 1, column=3).alignment = Alignment(wrap_text=True, vertical="top")
order = ["README"] + [s for s, _ in SHEETS]
wb._sheets = [wb[s] for s in order]
for s in ("Lists",):
    wb[s].sheet_properties.tabColor = "BFBFBF"
for s in ("Model_Base", "Model_Upside", "Model_Downside", "Monthly", "Annual", "Scenarios"):
    wb[s].sheet_properties.tabColor = T["accent"]
for s in ("Inputs", "Roles", "Hiring"):
    wb[s].sheet_properties.tabColor = T["warn"]
finish_workbook(wb, OUT, active="Dashboard")
print("saved", OUT, json.dumps({k: v for k, v in ROWS.items()}))
