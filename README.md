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
