# Blueprints

Every workbook follows the same flow: **README, then Dashboard (if any), then Inputs, then Data, then Calc/Summary, then Lists.** Data flows one way: Inputs and Data feed Calc, and Calc feeds the Dashboard. A dashboard never calculates from raw data directly, and nothing feeds back into Inputs.

Standard tabs:

| Tab | Holds | Rules |
|---|---|---|
| README | Purpose, steps, colour key, sheet links, version | Always first. Short. |
| Dashboard | KPI tiles, 2-4 charts, a status sentence | Formulas only, no typed numbers. Fits one landscape A4 page. |
| Inputs | Assumptions and settings | Cream input cells, a unit and note per line, named ranges. |
| Data / Transactions | One row per record, one column per field | No blank rows or merged cells, a single header row, dates as real dates, dropdowns, autofilter, frozen header. |
| Calc / Summary | Rollups and the model | Formulas only. Same column layout for every period. |
| Lists | Dropdown sources | Can be hidden after the build. |

Pick the blueprint closest to the request and adjust. The column lists below are starting points.

## 1. Budget (personal, household, event, department)
- Inputs: income, category budgets, savings target.
- Transactions: Date, Description, Category, Payment, Amount, Month (=DATE(YEAR(A2),MONTH(A2),1)).
- Summary: SUMIFS for category x month, Total, Budget, Variance.
- Dashboard: Total spend, Avg/month, Under/over, Savings rate. A line chart of spend vs budget and a donut by category.
- Working example: `scripts/example_budget_dashboard.py`.

## 2. Expense / reimbursement tracker
- Data: Date, Employee, Project, Category, Vendor, Amount, GST/VAT, Receipt (Y/N), Status (Submitted, Approved, Paid, Rejected).
- Calc: totals by employee and by project, with an aging column (=TODAY()-Date) for unpaid rows.
- Formatting: a status pill (`cf_status`), plus whole-row highlighting where Receipt="N".

## 3. Sales report / sales dashboard
- Data: Date, Invoice, Customer, Region, Product, Qty, Unit price, Discount %, Revenue (=Qty*Price*(1-Disc)), Rep.
- Calc: revenue by month x region, top 10 customers (LARGE + INDEX/MATCH, or SORT/TAKE in Excel 365), target vs actual, MoM % and YoY %.
- Dashboard: Revenue, Orders, Avg order value, % of target. Column chart by month, bar chart by region, data bars on the top-10 list.
- Working example: `scripts/example_sales_dashboard.py`.

## 4. Inventory / stock register
- Data: SKU, Item, Category, Unit, Opening, In, Out, Closing (=Opening+In-Out), Reorder level, Unit cost, Stock value.
- Formatting: highlight Closing<=Reorder level in amber and Closing=0 in red. Add a "Reorder?" column (=IF(H2<=I2,"Reorder","OK")).
- Optional: a Movements sheet with stock in and out per row, and Closing from SUMIFS.

## 5. Project plan / Gantt-style tracker
- Data: ID, Task, Owner, Start, End, Days (=NETWORKDAYS(Start,End)), % done, Status, Depends on.
- Timeline: one column per week with a header date. Cell formula =AND(week>=Start,week<=End). Conditional fill in `accent` where TRUE, and a darker fill for the done portion. Use 3-character columns.
- Formatting: highlight overdue rows (End<TODAY() and % done<1) in red.
- Working example: `scripts/example_project_gantt.py`.

## 6. Attendance / timesheet
- Rows are people and columns are days of the month (headers from =DATE(Year,Month,col)). Codes P/A/L/H/WFH come from a dropdown.
- Totals with COUNTIF per code. Weekends greyed with =WEEKDAY(date,2)>5.

## 7. Invoice / quotation (printable)
- One page, portrait A4, gridlines off. A logo area, a seller and buyer block, then line items: Item, HSN/SAC, Qty, Rate, Amount.
- Then Subtotal, Discount, tax lines (CGST/SGST or IGST for India, VAT for EU, GST for AU/NZ), Round off, and Grand total.
- Amount in words for INR: a lookup-table formula is long, so put the words in a note or fill them in with the build script.
- Print area set, margins 0.4, centred horizontally.
- Working example: `scripts/example_gst_invoice.py`.

## 8. Financial model (3-statement, business plan, DCF)
- Inputs, then Revenue build, Costs, P&L, Cash flow, Balance sheet (if asked), Valuation, Scenarios.
- Columns are periods, with the same column = the same period on every sheet. Years along row 4, with a flag row for actual vs forecast.
- Scenario switch: Inputs cell with a Base/Upside/Downside dropdown, and each driver =CHOOSE(MATCH(Scenario,{"Base","Upside","Downside"},0),b,u,d).
- Checks row: balance sheet balances (=ROUND(Assets-Liab-Equity,2)=0), cash never negative. Show a red/green CHECKS cell on the Dashboard.
- Sensitivity table: build it with formulas that vary one input each (Excel Data Tables do not survive openpyxl).

## 9. Habit / fitness / study tracker (personal, colourful)
- Rows are dates and columns are habits with ✔ from a dropdown. Streak with a helper column (=IF(B2="✔",prev+1,0)), and % done per week.
- Use the `festive`, `emerald` or `royal` theme, an icon set or data bars for % done, and a heatmap calendar (`cf_two_color`) for intensity.

## 10. Comparison / decision matrix
- Rows are options and columns are criteria with a weight row on top. Score =SUMPRODUCT(weights,scores). Rank with =RANK.EQ(score,scores).
- Formatting: a colour scale per criterion, the winner row bold with an `accent` border, and a small bar chart of the scores.

## Layout rules

- Leave column A narrow (2-3) on presentation sheets, as a margin.
- Leave a blank row between blocks and a 1-column gap between KPI tiles.
- Freeze panes under the header (and after the label column on wide tables).
- Set column widths on purpose: dates 12-14, names 20-32, money 12-16, % 9-10.
- Use the same column for the same thing on every period-based sheet.
- Merge cells only in titles, banners and KPI tiles, never inside data.
- Put chart source data in a labelled "Chart data" block under the dashboard or on Calc, never in hidden typed numbers.
- Print setup on every sheet a human will print: orientation, fit to 1 page wide, header row repeated.
