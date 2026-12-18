# Germany IT consulting & offshore delivery: 3-year business plan (v1.2, 2026-12-18)

The full plan is a Claude doc: https://claude.ai/artifact/9V3BrEGvYXZNpwJbsY4Z48

`model/` holds the inputs and monthly outputs of the jas-services-business-plan v1.0 financial model
(`jas-services-business-plan/skills/jas-services-business-plan/scripts/services_model.py` on `main`):

- `cfg_base.json`, `cfg_down.json`, `cfg_up.json`: base, downside and upside scenarios (EUR, 36 months from Jan 2027)
- `cfg_down_gated.json`: downside with year 2-3 hires halved
- `monthly_*.csv`: month-by-month revenue, costs, EBITDA, receivables and cash

Re-run a scenario:

    python3 services_model.py model/cfg_base.json --csv model/monthly_base.csv

v1.2 files (Delhi delivery centre, SAP data + embedded lines, growth team, partner consultancies):
`v12_base.json`, `v12_down.json`, `v12_up.json` and `v12_monthly_*.csv`. The earlier `cfg_*` files are v1.1.

## Excel workbook

`Business_Plan_Germany_2027-2029_v1.1.xlsx` is the whole v1.2 plan as one workbook, built with the
jas-excel-designer skill. The 36-month model runs on live formulas for Base, Upside and Downside at once
and reproduces the `v12_*` model results. Change cream cells on Inputs, Roles and Hiring and everything
recalculates; pick the scenario on the Dashboard. The workbook also covers the plan's text sections
(benchmark, company, market, EU–India FTA, competitors, services, go-to-market, operations, risks,
milestones, KPIs, scorecard, sources), with status dropdowns. Money figures show ₹ next to € (lakh and crore), driven by the exchange rate on Inputs.

`workbook/build_xlsx.py` rebuilds it (needs the jas-excel-designer `xlsx_style.py` helpers on the path):

    python3 workbook/build_xlsx.py Business_Plan_Germany_2027-2029_v1.1.xlsx
