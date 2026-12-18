#!/usr/bin/env python3
"""JAS services financial model: monthly, utilization-driven P&L and cash flow.

Usage:
    python3 services_model.py config.json            # markdown report to stdout
    python3 services_model.py config.json --csv out.csv   # also write monthly CSV

The config format is shown in ../references/example_config.json.
Standard library only.
"""
import csv
import json
import sys


def hires_at(role, month):
    """Headcount of a role in a given month (1-based) from its hiring plan."""
    count = role.get("start_count", 0)
    for h in role.get("hires", []):
        if month >= h["month"]:
            count += h["count"]
    return max(count, 0)


def ramp_factor(month, ramp_months):
    """Billable demand ramps linearly up to 100% over ramp_months."""
    if ramp_months <= 0:
        return 1.0
    return min(1.0, month / ramp_months)


def run(cfg):
    months = cfg.get("months", 36)
    hours = cfg.get("billable_hours_per_month", 160)
    roles = cfg["roles"]
    oh = cfg["overheads"]
    sales = cfg.get("sales", {})
    dso_months = cfg.get("dso_days", 45) / 30.0
    cash = cfg.get("opening_cash", 0.0)
    tax_rate = cfg.get("tax_rate", 0.0)
    ramp = cfg.get("demand_ramp_months", 6)
    new_hire_ramp = cfg.get("new_hire_ramp_months", 3)
    rate_growth = cfg.get("annual_rate_increase", 0.0)
    salary_growth = cfg.get("annual_salary_increase", 0.0)

    rows = []
    receivables = 0.0
    for m in range(1, months + 1):
        year_idx = (m - 1) // 12
        rate_mult = (1 + rate_growth) ** year_idx
        sal_mult = (1 + salary_growth) ** year_idx
        rf = ramp_factor(m, ramp)

        revenue = 0.0
        delivery_cost = 0.0
        billable_heads = 0
        billed_hours = 0.0
        capacity_hours = 0.0
        for r in roles:
            n = hires_at(r, m)
            cost = n * r["monthly_cost"] * sal_mult
            if r.get("billable", True):
                billable_heads += n
                base_util = r.get("utilization", 0.75)
                # Founding team follows the demand ramp; each later hire ramps over its first months.
                h = r.get("start_count", 0) * hours * base_util * rf
                for hire in r.get("hires", []):
                    if m >= hire["month"]:
                        hf = ramp_factor(m - hire["month"] + 1, new_hire_ramp)
                        h += hire["count"] * hours * base_util * min(rf, hf)
                capacity_hours += n * hours
                billed_hours += h
                revenue += h * r["hourly_rate"] * rate_mult
                delivery_cost += cost
            else:
                delivery_cost += cost if r.get("in_cogs", False) else 0.0

        non_billable_payroll = sum(
            hires_at(r, m) * r["monthly_cost"] * sal_mult
            for r in roles
            if not r.get("billable", True) and not r.get("in_cogs", False)
        )
        revenue += cfg.get("other_monthly_revenue", 0.0) * rf
        gross = revenue - delivery_cost

        marketing = oh.get("marketing_pct_revenue", 0.0) * revenue + oh.get("marketing_fixed", 0.0)
        commissions = sales.get("commission_pct", 0.0) * revenue
        fixed = (
            oh.get("rent", 0.0)
            + oh.get("tools_per_head", 0.0) * sum(hires_at(r, m) for r in roles)
            + oh.get("admin_other", 0.0)
        )
        opex = non_billable_payroll + marketing + commissions + fixed
        ebitda = gross - opex
        tax = max(ebitda, 0.0) * tax_rate
        net = ebitda - tax

        # Cash: receivables are held at DSO worth of revenue; costs are paid in the month.
        new_receivables = revenue * dso_months
        collected = revenue - (new_receivables - receivables)
        receivables = new_receivables
        cash += collected - (delivery_cost + opex + tax)
        cash += sum(f["amount"] for f in cfg.get("funding", []) if f["month"] == m)

        rows.append({
            "month": m,
            "headcount": sum(hires_at(r, m) for r in roles),
            "billable_heads": billable_heads,
            "utilization": billed_hours / capacity_hours if capacity_hours else 0.0,
            "revenue": revenue,
            "delivery_cost": delivery_cost,
            "gross_profit": gross,
            "opex": opex,
            "ebitda": ebitda,
            "net_profit": net,
            "receivables": receivables,
            "cash": cash,
        })
    return rows


def pipeline_check(cfg, rows):
    """Deals and leads needed per year to hit the modelled revenue."""
    s = cfg.get("sales", {})
    deal = s.get("avg_deal_size")
    win = s.get("win_rate")
    lead_to_opp = s.get("lead_to_opportunity")
    if not (deal and win):
        return []
    out = []
    for y in range(len(rows) // 12):
        rev = sum(r["revenue"] for r in rows[y * 12:(y + 1) * 12])
        new_rev = rev * (1 - s.get("repeat_revenue_share", 0.0))
        deals = new_rev / deal
        opps = deals / win
        leads = opps / lead_to_opp if lead_to_opp else None
        out.append((y + 1, rev, new_rev, deals, opps, leads))
    return out


def fmt(x, cur):
    sign = "-" if x < 0 else ""
    x = abs(x)
    if x >= 1e7 and cur in ("INR", "₹"):
        return f"{sign}{cur} {x/1e7:.2f} Cr"
    if x >= 1e5 and cur in ("INR", "₹"):
        return f"{sign}{cur} {x/1e5:.2f} L"
    if x >= 1e6:
        return f"{sign}{cur} {x/1e6:.2f}M"
    if x >= 1e3:
        return f"{sign}{cur} {x/1e3:.1f}K"
    return f"{sign}{cur} {x:.0f}"


def report(cfg, rows):
    cur = cfg.get("currency", "USD")
    lines = [f"# Services model: {cfg.get('name', 'Plan')}", ""]
    lines.append("| Year | Revenue | Gross margin | EBITDA | EBITDA % | Year-end headcount | Avg utilization | Revenue / head | Year-end cash |")
    lines.append("|---|---|---|---|---|---|---|---|---|")
    for y in range(len(rows) // 12):
        ys = rows[y * 12:(y + 1) * 12]
        rev = sum(r["revenue"] for r in ys)
        gp = sum(r["gross_profit"] for r in ys)
        eb = sum(r["ebitda"] for r in ys)
        avg_head = sum(r["headcount"] for r in ys) / 12
        util = sum(r["utilization"] for r in ys) / 12
        lines.append(
            f"| Y{y+1} | {fmt(rev, cur)} | {gp/rev*100 if rev else 0:.1f}% | {fmt(eb, cur)} | "
            f"{eb/rev*100 if rev else 0:.1f}% | {ys[-1]['headcount']} | {util*100:.0f}% | "
            f"{fmt(rev/avg_head if avg_head else 0, cur)} | {fmt(ys[-1]['cash'], cur)} |"
        )
    be = next((r["month"] for r in rows if r["ebitda"] > 0), None)
    low = min(rows, key=lambda r: r["cash"])
    lines += [
        "",
        f"- First EBITDA-positive month: {('M' + str(be)) if be else 'not reached'}",
        f"- Lowest cash point: {fmt(low['cash'], cur)} in M{low['month']}"
        + ("  **(negative: funding needed)**" if low["cash"] < 0 else ""),
        f"- Receivables at end: {fmt(rows[-1]['receivables'], cur)} (DSO {cfg.get('dso_days', 45)} days)",
    ]
    pc = pipeline_check(cfg, rows)
    if pc:
        lines += ["", "## Pipeline needed", "",
                  "| Year | Revenue | From new clients | Deals to win | Opportunities | Leads |",
                  "|---|---|---|---|---|---|"]
        for y, rev, new_rev, deals, opps, leads in pc:
            lines.append(f"| Y{y} | {fmt(rev, cur)} | {fmt(new_rev, cur)} | {deals:.0f} | {opps:.0f} | "
                         f"{'' if leads is None else f'{leads:.0f}'} |")
    return "\n".join(lines)


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    with open(sys.argv[1]) as f:
        cfg = json.load(f)
    rows = run(cfg)
    print(report(cfg, rows))
    if "--csv" in sys.argv:
        path = sys.argv[sys.argv.index("--csv") + 1]
        with open(path, "w", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
            w.writeheader()
            for r in rows:
                w.writerow({k: round(v, 2) if isinstance(v, float) else v for k, v in r.items()})
        print(f"\nMonthly CSV written to {path}")


if __name__ == "__main__":
    main()
