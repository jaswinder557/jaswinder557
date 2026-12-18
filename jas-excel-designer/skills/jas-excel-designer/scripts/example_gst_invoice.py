#!/usr/bin/env python3
"""Example build: a printable one-page GST tax invoice (India) with live formulas.
CGST+SGST when seller and buyer are in the same state, otherwise IGST.

Usage: python3 example_gst_invoice.py [out.xlsx] [--theme corporate]
"""
import sys
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent))
from xlsx_style import *  # noqa: E402,F401,F403

args = [a for a in sys.argv[1:] if not a.startswith("--")]
out = args[0] if args else "GST_Invoice_v1.0.xlsx"
theme_name = sys.argv[sys.argv.index("--theme") + 1] if "--theme" in sys.argv else "corporate"
T = THEMES[theme_name]
MONEY = "inr"
F = T["font"]

wb = new_workbook()
ws = wb.active
ws.title = "Invoice"
setup_sheet(ws, T, widths={"A": 2, "B": 6, "C": 34, "D": 11, "E": 7, "F": 13, "G": 9, "H": 15})


def lab(cell, text, bold=True, color=None, size=10):
    ws[cell] = text
    ws[cell].font = Font(name=F, bold=bold, size=size, color=color or T["dark"])


def inp(cell, value, fmt=None):
    ws[cell] = value
    ws[cell].fill = fill(T["input"])
    ws[cell].font = Font(name=F, color="1F4E9E")
    if fmt:
        ws[cell].number_format = FMT.get(fmt, fmt)


# Banner
ws.merge_cells("B1:E1")
ws["B1"] = "Your Company Name"
ws["B1"].font = Font(name=F, size=18, bold=True, color="FFFFFF")
ws.merge_cells("F1:H1")
ws["F1"] = "TAX INVOICE"
ws["F1"].font = Font(name=F, size=16, bold=True, color="FFFFFF")
ws["F1"].alignment = Alignment(horizontal="right", vertical="center")
for c in "BCDEFGH":
    ws[f"{c}1"].fill = fill(T["primary"])
ws.row_dimensions[1].height = 36
ws["B1"].alignment = Alignment(vertical="center", indent=1)

# Seller and invoice details
inp("B3", "Street address, City, PIN")
ws.merge_cells("B3:D3")
inp("B4", "GSTIN: 00AAAAA0000A0Z0")
ws.merge_cells("B4:D4")
inp("B5", "email@example.com  \u00b7  +91 00000 00000")
ws.merge_cells("B5:D5")
for r, (k, v, f) in enumerate([("Invoice no.", "INV-2027-001", None),
                               ("Invoice date", date(2027, 1, 15), "date"),
                               ("Due date", "=G4+15", "date"),
                               ("Seller state", "Punjab", None)], 3):
    lab(f"F{r}", k)
    ws.merge_cells(f"G{r}:H{r}")
    if isinstance(v, str) and v.startswith("="):
        ws[f"G{r}"] = v
        ws[f"G{r}"].number_format = FMT[f]
    else:
        inp(f"G{r}", v, f)
    ws[f"G{r}"].alignment = Alignment(horizontal="right")

# Bill to
r = 8
ws.merge_cells(f"B{r}:H{r}")
lab(f"B{r}", "BILL TO", color="FFFFFF")
for c in "BCDEFGH":
    ws[f"{c}{r}"].fill = fill(T["accent"])
for i, v in enumerate(["Client Company Pvt Ltd", "Client address, City, PIN",
                       "GSTIN: 00BBBBB0000B0Z0"], r + 1):
    ws.merge_cells(f"B{i}:D{i}")
    inp(f"B{i}", v)
lab(f"F{r+1}", "Buyer state")
ws.merge_cells(f"G{r+1}:H{r+1}")
inp(f"G{r+1}", "Punjab")
lab(f"F{r+2}", "Tax type")
ws.merge_cells(f"G{r+2}:H{r+2}")
ws[f"G{r+2}"] = f'=IF(G6=G{r+1},"CGST + SGST","IGST")'
ws[f"G{r+2}"].font = Font(name=F, bold=True, color=T["accent"])
STATES = ["Punjab", "Haryana", "Delhi", "Maharashtra", "Karnataka", "Tamil Nadu",
          "Gujarat", "Uttar Pradesh", "West Bengal", "Telangana", "Other"]
add_list_validation(ws, f"G6 G{r+1}", STATES)

# Line items
h = 13
header_row(ws, h, 2, ["#", "Description", "HSN/SAC", "Qty", "Rate", "GST %", "Amount"], T)
items = [("Website design and development", "998314", 1, 85000, 0.18),
         ("Annual hosting and maintenance", "998315", 1, 24000, 0.18),
         ("Content writing (pages)", "998391", 12, 1500, 0.18),
         ("", "", None, None, None), ("", "", None, None, None), ("", "", None, None, None)]
i0 = h + 1
for i, (d, hsn, q, rate, g) in enumerate(items):
    rr = i0 + i
    ws.cell(row=rr, column=2, value=f'=IF(C{rr}="","",ROW()-{h})')
    for col, v in ((3, d), (4, hsn), (5, q), (6, rate), (7, g)):
        ws.cell(row=rr, column=col, value=v if v not in ("",) else None)
    ws.cell(row=rr, column=8, value=f'=IF(C{rr}="","",E{rr}*F{rr})')
i1 = i0 + len(items) - 1
style_table(ws, i0, i1, 2, 8, T, formats={6: MONEY, 7: "0%", 8: MONEY},
            input_cols=[3, 4, 5, 6, 7], autofilter=False)
add_list_validation(ws, f"G{i0}:G{i1}", ["0", "0.05", "0.12", "0.18", "0.28"])
add_number_validation(ws, f"E{i0}:F{i1}", 0)

# Totals
t = i1 + 2
same = f"$G${r+1}=$G$6"
rows = [
    ("Subtotal", f"=SUM(H{i0}:H{i1})"),
    ("Discount", 0),
    ("Taxable value", f"=H{t}-H{t+1}"),
    ("CGST", f"=IF({same},SUMPRODUCT(E{i0}:E{i1},F{i0}:F{i1},G{i0}:G{i1})/2*(1-H{t+1}/MAX(H{t},1)),0)"),
    ("SGST", f"=H{t+3}"),
    ("IGST", f"=IF({same},0,SUMPRODUCT(E{i0}:E{i1},F{i0}:F{i1},G{i0}:G{i1})*(1-H{t+1}/MAX(H{t},1)))"),
    ("Round off", f"=ROUND(H{t+2}+H{t+3}+H{t+4}+H{t+5},0)-(H{t+2}+H{t+3}+H{t+4}+H{t+5})"),
]
for k, (label, val) in enumerate(rows):
    rr = t + k
    ws.merge_cells(f"F{rr}:G{rr}")
    lab(f"F{rr}", label, bold=False, color="000000")
    ws[f"H{rr}"] = val
    ws[f"H{rr}"].number_format = FMT["num"] if label == "Round off" else FMT[MONEY]
    ws[f"H{rr}"].border = NO_GRID_BORDER
    if label == "Discount":
        inp(f"H{rr}", 0, MONEY)
g = t + len(rows)
ws.merge_cells(f"F{g}:G{g}")
ws[f"F{g}"] = "GRAND TOTAL"
ws[f"H{g}"] = f"=SUM(H{t+2}:H{t+6})"
for c in "FGH":
    ws[f"{c}{g}"].fill = fill(T["primary"])
    ws[f"{c}{g}"].font = Font(name=F, bold=True, size=12, color="FFFFFF")
ws[f"H{g}"].number_format = FMT[MONEY]
ws.row_dimensions[g].height = 24
cf_status(ws, f"G{r+2}", {"IGST": "warn"}, T)

# Bank details and notes (left of totals)
lab(f"B{t}", "Bank details")
for k, v in enumerate(["Bank: Your Bank", "A/c no.: 000000000000", "IFSC: XXXX0000000",
                       "UPI: yourname@bank"], 1):
    ws.merge_cells(f"B{t+k}:D{t+k}")
    inp(f"B{t+k}", v)
lab(f"B{t+6}", "Terms")
ws.merge_cells(f"B{t+7}:D{t+8}")
inp(f"B{t+7}", "Payment due within 15 days. Late payment: 1.5% per month.")
ws[f"B{t+7}"].alignment = Alignment(wrap_text=True, vertical="top")
ws.merge_cells(f"F{g+3}:H{g+3}")
ws[f"F{g+3}"] = "Authorised signatory"
ws[f"F{g+3}"].alignment = Alignment(horizontal="center")
ws[f"F{g+3}"].border = Border(top=Side(style="thin", color="7F7F7F"))
ws.merge_cells(f"B{g+5}:H{g+5}")
ws[f"B{g+5}"] = "Thank you for your business!"
ws[f"B{g+5}"].font = Font(name=F, italic=True, color=T["accent"], size=11)
ws[f"B{g+5}"].alignment = Alignment(horizontal="center")

print_setup(ws, landscape=False, area=f"A1:H{g+5}")
readme_sheet(wb, "GST Tax Invoice",
             "One-page printable GST invoice. Tax type switches by buyer state.",
             ["Fill the cream cells: your details, invoice no. and date, buyer, items.",
              "Pick seller and buyer states; CGST+SGST or IGST is chosen automatically.",
              "Print or save as PDF (File > Export). Copy the sheet for the next invoice."],
             T, version="v1.0", date=date.today().isoformat(),
             sheets=[("Invoice", "The invoice page")])
finish_workbook(wb, out, active="Invoice")
print(f"Saved {out} with theme '{theme_name}'")
