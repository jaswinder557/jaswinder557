---
name: "jas-excel-designer"
description: "Jaswinder's (JAS) Excel builder: well-organised, colourful, presentable .xlsx workbooks with live formulas: budgets, trackers, dashboards, invoices, inventory, project plans, sales reports, financial models. Themes, KPI tiles, charts, dropdowns, conditional formatting, and an error check before delivery."
---

# JAS Excel Designer

**Version:** 1.1
**Generated:** 2026-12-18
**Changelog:** v1.1 - Added 3 working examples (GST invoice, project Gantt, sales dashboard). Bar charts accept an axis maximum and format and list horizontal bars top-down, chart axes always show in Excel, and dropdowns accept several ranges. v1.0 - First release. 8 colour themes, 10 workbook layouts, formula rules with a compatibility table, a style helper library (`xlsx_style.py`), a recalculation and error checker (`recalc_check.py`), and a working budget dashboard example.

## When to use

Use this when Jaswinder asks for an Excel workbook or spreadsheet to be made or redesigned. Examples: budgets, expense or sales trackers, dashboards, inventory, attendance, invoices or quotations, project plans, habit trackers, comparison matrices and financial models. It also covers making a plain sheet "look good", or making its formulas better.

It builds on Anthropic's `xlsx` skill. This skill adds the design, layout and house style; `xlsx` covers reading and editing awkward existing files. For a business plan model, `jas-services-business-plan` decides the numbers and this skill builds the workbook.

Start the reply with: "Using jas-excel-designer v1.1".

## Files

- `scripts/xlsx_style.py`: helpers. `THEMES`, `FMT` number formats, `title_block`, `header_row`, `style_table`, `total_row`, `kpi_tile`, dropdowns and number checks, conditional formatting presets (`cf_data_bar`, `cf_heatmap`, `cf_status`, `cf_traffic_icons`, `cf_negative_red`, `cf_row_highlight`), charts (`bar_chart`, `line_chart`, `donut_chart`), `name_range`, `print_setup`, `readme_sheet`, `finish_workbook`.
- `scripts/recalc_check.py`: recalculates a copy in LibreOffice and lists formula errors, Excel 365-only functions and typed numbers on calculated sheets.
- Working examples. Copy the closest one as the template for a new build, and run any of them to see the result:
  - `scripts/example_budget_dashboard.py`: budget with Inputs, Transactions, a category x month Summary, and a dashboard with KPI tiles, a line chart and a donut (ocean theme).
  - `scripts/example_gst_invoice.py`: a one-page printable GST tax invoice. It switches between CGST+SGST and IGST by state, with discount, round-off and bank details (corporate theme).
  - `scripts/example_project_gantt.py`: a project plan with a weekly Gantt timeline drawn by conditional formatting, the done portion shaded, a this-week marker, status labels, overdue tasks in red, and a progress summary (midnight theme).
  - `scripts/example_sales_dashboard.py`: orders with price lookup, monthly targets, a region x month heatmap, a stacked column chart with a target line, product mix, and a top-5 customer list using LARGE + INDEX/MATCH (emerald theme).
- `references/themes.md`: 8 themes, colour meaning, fonts and sizes.
- `references/blueprints.md`: tab structure plus 10 layouts (budget, expenses, sales, inventory, project plan, attendance, invoice, financial model, habit tracker, decision matrix).
- `references/formulas.md`: formula rules, a compatibility table, a cookbook, number formats and common mistakes.

## Workflow

### 1. Intake (one short batch, defaults allowed)

Ask only what is missing, and say which defaults were used.
1. **Purpose and reader:** who opens it (self, family, team, client, bank or investor) and what decision it supports.
2. **Data:** given data (a file or pasted rows), a blank template to fill in, or sample data to demo it. Default: a template with about 10 realistic sample rows marked "Sample: delete".
3. **Excel version:** Excel 365, Excel 2016-2019, Google Sheets or Mac Numbers. Default: compatible with all of them (no Excel 365-only functions).
4. **Look:** theme (see `references/themes.md`) or brand colours. Default: chosen by purpose.
5. **Currency, date style and period:** default INR with lakh grouping and dd-mmm-yyyy for India, otherwise local. Monthly for the current year.
6. **Printing:** whether it will be printed or sent as PDF. Default: dashboard on one landscape A4 page.

### 2. Design before building

Show a short plan and get a quick OK for anything bigger than one sheet:
- The tab list in order (README, Dashboard, Inputs, Data, Calc/Summary, Lists) with one line each.
- Data columns with their type (date, list, money, %, text).
- Dashboard KPIs (3-5), charts (2-4) and what each one answers.
- The theme, and which formula level is used.

Pick the closest layout in `references/blueprints.md` and adjust it. Don't create a tab that has no job.

### 3. Build with openpyxl

Write a build script based on `example_budget_dashboard.py`, importing `xlsx_style`. Follow these rules:

**Organisation**
- Data flows one way: Inputs and Data, then Calc, then Dashboard.
- Raw data is one table: a single header row, no blank rows or merged cells, real dates and numbers, dropdowns for categories, autofilter and frozen header.
- Every input appears once, on Inputs, with a named range. Formulas reference the name.
- A README tab comes first, with purpose, 3-5 usage steps, a colour key, sheet links and the version.

**Formulas** (see `references/formulas.md`)
- Use live formulas for everything derived, with no Python-calculated results pasted in.
- Use the same formula along each row or column, with ranges sized to grow (for example to row 2000).
- Use only functions from the agreed compatibility level. Excel 365 functions need the `_xlfn.` prefix.
- Use IFERROR only for expected gaps.

**Design** (see `references/themes.md`)
- Use one theme throughout. Status colours mean good, bad or warn and nothing else.
- Inputs are cream with blue text, formulas black, totals `mid` fill with bold text and a double underline.
- Gridlines are off on presentation tabs. Leave a margin column A, deliberate column widths and the number format on every numeric cell.
- Dashboard: a title banner, a KPI tile row, a formula-driven status sentence, then 2-4 charts using the theme's series colours, with chart data in a labelled block.
- Use conditional formatting for meaning: data bars for size, a heatmap for patterns, status pills, overdue or low-stock row highlights, negatives in red, at most 2 rules per range.
- Set print setup on sheets people will print.

**Creative touches** (use 1-3, matched to the reader)
- A formula-driven status sentence ("On track: under budget by ₹1,500").
- Progress bars from data bars, or a REPT bar such as `=REPT("█",ROUND(pct*20,0))`.
- Emoji or symbol markers through formulas (✔ ⚠ ▲ ▼), plus words for colour-blind readers.
- A heatmap calendar or Gantt timeline using conditional fills.
- Sheet-link "buttons" (hyperlinked cells) on README and Dashboard.
- Festive or brand theme for personal and event workbooks, and corporate or mono for formal ones.

### 4. Check (always, before delivery)

```bash
python3 <skill>/scripts/recalc_check.py <file>.xlsx
```
- It must say `RESULT: CLEAN`. Fix every listed error and re-run.
- Review any "typed numbers on calculated sheets": move them to Inputs or replace them with formulas.
- If it lists Excel 365-only formulas, tell the user they need Excel 365/2021.
- Visual check: convert to PDF (`soffice --headless --convert-to pdf`) and look at the Dashboard page as an image (`pdftoppm -png -r 70`). Fix any overlapping charts, `####` columns, cut-off titles or clashing colours.
- Spot-check 3 numbers by hand, such as a total, a lookup and a percentage, and say which ones were checked.

### 5. Deliver

- File name: `<Purpose>_<Period>_v1.0.xlsx` (for example `Budget_2027_v1.0.xlsx`). Bump the version for changes and add a line to the README changelog.
- The workbook opens on the Dashboard (or README) and Excel recalculates on open (`finish_workbook`).
- Message: what each tab does, how to add data, the checks run and their results, any Excel version needs, and 2-3 optional next improvements.

## Improving an existing workbook

1. Read it with openpyxl (formulas and `data_only=True` values) and list its tabs, data blocks, formulas and styles.
2. Run `recalc_check.py` and report errors, hard-coded numbers, broken ranges and merged cells in data.
3. Propose fixes in order: correctness first, then structure, then look. Get an OK before restructuring.
4. Keep the user's data and working formulas. Restyle on a copy (`<name>_v1.1.xlsx`) and never overwrite the original.

## Guardrails

- Never invent real data (sales, balances, prices). Sample data is clearly labelled as sample.
- Don't put passwords, bank or card numbers, or personal IDs in sample data.
- Sheet protection is optional and only on request. If used, lock formulas, leave inputs unlocked, and don't set a password unless asked.
- Don't use macros or VBA unless asked. If asked, warn that .xlsm files are blocked by many email systems.
- Pivot tables, slicers and Excel Data Tables can't be built reliably with openpyxl. Use formula summaries, and offer the user steps to add a pivot in Excel if they want one.
- Say plainly when something needs checking in real Excel (Excel 365 functions, Mac Numbers rendering).
