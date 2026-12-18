# Jaswinder's Claude skills

## jas-services-business-plan (v1.0)

Business plans for software services firms: dev agencies, IT services, staff augmentation, managed services and consulting. Unlike generic startup/SaaS plan skills, it models revenue as **people x billable hours x rate x utilization**.

What it does:
- 10-step plan: intake, market and niche (bottom-up sizing), competition and positioning, offer and pricing (rate card and break-even check), go-to-market and pipeline maths, delivery and team, financial model, risks, milestones, viability scorecard.
- `scripts/services_model.py`: monthly 3-year P&L and cash model with hiring plan, utilization, new-hire ramp, DSO, salary and rate increases, and the pipeline needed. Standard-library Python.
- `references/benchmarks.md`: rule-of-thumb ranges used by the 12-check scorecard.
- `references/example_config.json`: an illustrative 8-person India agency serving US/EU clients.

Try the model:

```bash
python3 jas-services-business-plan/skills/jas-services-business-plan/scripts/services_model.py jas-services-business-plan/skills/jas-services-business-plan/references/example_config.json
```

### Install

- **claude.ai / Claude app:** upload `dist/jas-services-business-plan.zip` as a skill (Settings > Capabilities > Skills).
- **Claude Code:** copy `jas-services-business-plan/skills/jas-services-business-plan` into `~/.claude/skills/`, or add this folder as a plugin.

## jas-excel-designer (v1.1)

Builds well-organised, colourful, presentable Excel workbooks with live formulas: budgets, expense and sales trackers, dashboards, inventory, attendance, invoices, project plans, habit trackers, decision matrices and financial models.

What it does:
- 5-step workflow: intake, design plan, build, check, deliver. Tabs always flow README, Dashboard, Inputs, Data, Calc, Lists.
- `scripts/xlsx_style.py`: openpyxl helpers for 8 themes (corporate, ocean, emerald, sunset, royal, festive, mono, midnight), KPI tiles, styled tables and totals, dropdowns, conditional-format presets, themed charts, named ranges, print setup, README tab. Includes an Indian lakh/crore ₹ number format.
- `scripts/recalc_check.py`: recalculates a copy in LibreOffice and lists formula errors, Excel 365-only functions and typed numbers on calculated sheets.
- 4 working examples in `scripts/`: budget dashboard, GST invoice, project plan with a Gantt timeline, and sales dashboard. The built .xlsx files and preview images are in `jas-excel-designer/examples/`.
- `references/`: themes and colour rules, 10 workbook layouts, formula rules and a cookbook.

Try an example (any of the four, with any theme):

```bash
python3 jas-excel-designer/skills/jas-excel-designer/scripts/example_budget_dashboard.py Budget.xlsx --theme festive
python3 jas-excel-designer/skills/jas-excel-designer/scripts/recalc_check.py Budget.xlsx
```

Needs Python 3 with `openpyxl`; the checker also needs LibreOffice.

### Install

- **claude.ai / Claude app:** upload `dist/jas-excel-designer.zip` as a skill (Settings > Capabilities > Skills).
- **Claude Code:** copy `jas-excel-designer/skills/jas-excel-designer` into `~/.claude/skills/`, or add this folder as a plugin.

## Using these skills in Claude Code

`.claude/skills/` links to every skill in this repo, so any Claude Code session opened on this repository loads them automatically. To use them in other projects, copy each `<skill>/skills/<skill>` folder into `~/.claude/skills/`.
