# Germany IT consulting & offshore delivery: 3-year business plan (v1.0, 2026-12-18)

The full plan is a Claude doc: https://claude.ai/artifact/9V3BrEGvYXZNpwJbsY4Z48

`model/` holds the inputs and monthly outputs of the jas-services-business-plan v1.0 financial model
(`jas-services-business-plan/skills/jas-services-business-plan/scripts/services_model.py` on `main`):

- `cfg_base.json`, `cfg_down.json`, `cfg_up.json`: base, downside and upside scenarios (EUR, 36 months from Jan 2027)
- `cfg_down_gated.json`: downside with year 2-3 hires halved
- `monthly_*.csv`: month-by-month revenue, costs, EBITDA, receivables and cash

Re-run a scenario:

    python3 services_model.py model/cfg_base.json --csv model/monthly_base.csv
