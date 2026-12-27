"""Check that the typed data agrees with itself before anything else runs.

A failed check stops the build. The one known gap in the filings (FY2024 cash flow
lines add to 2 less than the printed total) is listed so it cannot grow unnoticed.
"""
from __future__ import annotations

import pandas as pd

from model import ROOT, load_inputs

DATA = ROOT / "data"


def table(name: str) -> pd.DataFrame:
    return pd.read_csv(DATA / name).set_index("line").astype(float)


def checks() -> list[tuple[str, float, float]]:
    """Each item is (name, difference, tolerance)."""
    i, b, c = table("income_statement.csv"), table("balance_sheet.csv"), table("cash_flow.csv")
    out = []

    def add(name, series, tolerance=0.5):
        for year, v in series.items():
            out.append((f"{name}, {year}", float(v), tolerance))

    add("Costs add to the total", i.loc["Cost of service revenue":"Restructuring"].sum() - i.loc["Total costs and expenses"])
    add("Revenue less costs is operating income", i.loc["Total revenue"] - i.loc["Total costs and expenses"] - i.loc["Operating income"])
    add("Income before tax", i.loc["Operating income":"Interest and other income"].sum() - i.loc["Income before tax"])
    add("Net income", i.loc["Income before tax"] - i.loc["Income tax"] - i.loc["Net income"])
    add("Earnings per share", i.loc["Net income"] / i.loc["Diluted shares"] - i.loc["Diluted EPS"], 0.03)
    add("Current assets", b.loc["Cash and equivalents":"Prepaid and other current assets"].sum() - b.loc["Current assets before customer funds"])
    add("Total assets", b.loc["Total current assets"] + b.loc["Long term investments":"Other assets"].sum() - b.loc["Total assets"])
    add("Total liabilities", b.loc["Current liabilities before customer funds"] + b.loc["Funds payable to customers":"Other long term liabilities"].sum() - b.loc["Total liabilities"])
    add("Balance sheet balances", b.loc["Total liabilities"] + b.loc["Stockholders equity"] - b.loc["Total assets"])
    cfo = c.loc["Net income":"Changes in operating assets and liabilities"].sum() - c.loc["Cash from operations"]
    add("Cash from operations", cfo, 2.0)
    add("Cash from investing", c.loc["Capital expenditure":"Other investing"].sum() - c.loc["Cash used in investing"])
    add("Cash from financing", c.loc["Share buybacks":"Customer funds and other financing"].sum() - c.loc["Cash used in financing"])

    s = pd.read_csv(DATA / "segments_annual.csv")
    q = pd.read_csv(DATA / "segments_quarterly.csv")
    r = pd.read_csv(DATA / "revenue_lines.csv").set_index("fiscal_year")
    for y in (2024, 2025, 2026):
        total = i.loc["Total revenue", f"FY{y}"]
        out.append((f"Segment revenue adds to the total, FY{y}", s[s.fiscal_year == y].revenue.sum() - total, 0.5))
        lines = r.loc[y, ["online_ecosystem", "desktop_ecosystem", "turbotax", "credit_karma", "protax", "mailchimp"]].sum()
        out.append((f"Business lines add to the total, FY{y}", lines - total, 1.5))
    for tag, y in (("FY25", 2025), ("FY26", 2026)):
        part = q[q.quarter.str.startswith(tag)]
        out.append((f"Quarters add to the year, revenue, FY{y}", part.total_revenue.sum() - i.loc["Total revenue", f"FY{y}"], 1.5))
        out.append((f"Quarters add to the year, adjusted profit, FY{y}",
                    part.adjusted_operating_income.sum() - i.loc["Adjusted operating income including stock compensation", f"FY{y}"], 1.5))
    x = load_inputs()
    profit = s[s.fiscal_year == 2026].operating_income.sum() - i.loc["Adjusted operating income including stock compensation", "FY2026"]
    out.append(("Shared cost input", profit - x["shared_cost_fy26"], 0.5))

    peer = pd.read_csv(DATA / "peer_financials.csv").set_index("ticker").loc["INTU"]
    adjusted = i.loc["Adjusted operating income including stock compensation", "FY2026"]
    out.append(("Intuit row in the rival table, profit", peer[["reported_profit", "amortization_added", "other_added"]].sum() - adjusted, 0.5))
    capital = b.loc["Stockholders equity"] + b.loc["Short term debt"] + b.loc["Long term debt"] - b.loc[["Cash and equivalents", "Investments", "Long term investments"]].sum()
    out.append(("Intuit row in the rival table, capital", peer.equity + peer.debt - peer.cash - capital["FY2026"], 0.5))
    out.append(("Intuit row in the rival table, capital a year earlier", peer.equity_prior + peer.debt_prior - peer.cash_prior - capital["FY2025"], 0.5))

    ids = set(pd.read_csv(DATA / "sources.csv").id)
    for f in ("valuation_inputs.csv", "segments_annual.csv", "operating_metrics.csv", "irs_efile.csv", "competitors.csv", "peer_financials.csv", "quickbooks_economics.csv"):
        missing = set(pd.read_csv(DATA / f).source_id) - ids
        out.append((f"Every row in {f} names a listed source", len(missing), 0))
    return out


if __name__ == "__main__":
    bad = [c for c in checks() if abs(c[1]) > c[2]]
    for name, diff, tol in bad:
        print(f"FAIL  {name}: off by {diff:g} (allowed {tol:g})")
    print(f"{len(checks()) - len(bad)} of {len(checks())} data checks passed")
    raise SystemExit(1 if bad else 0)
