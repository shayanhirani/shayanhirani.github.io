"""Valuation engine for the Intuit project.

The Excel workbook runs the same arithmetic with live formulas. This module is a
second, independent implementation, so a mistake in one shows up as a mismatch
with the other (see tests/test_model.py).

All money is in millions of US dollars. Fiscal years end on July 31.
"""
from __future__ import annotations

import csv
from dataclasses import dataclass, field
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
EXPLICIT = [2027, 2028, 2029, 2030, 2031]
FADE = [2032, 2033, 2034, 2035, 2036]
YEARS = EXPLICIT + FADE
SCENARIOS = ["bear", "base", "bull"]


def load_inputs(path: Path | None = None) -> dict[str, float]:
    """Read data/valuation_inputs.csv into a name to value dictionary."""
    path = path or ROOT / "data" / "valuation_inputs.csv"
    with open(path, newline="", encoding="utf-8") as f:
        return {r["name"]: float(r["value"]) for r in csv.DictReader(f)}


def load_scenario(name: str, path: Path | None = None) -> dict[str, dict[int, float]]:
    """Read one scenario. Blank cells are skipped."""
    path = path or ROOT / "data" / "assumptions.csv"
    out: dict[str, dict[int, float]] = {}
    with open(path, newline="", encoding="utf-8") as f:
        for r in csv.DictReader(f):
            if r["scenario"] == name:
                out[r["driver"]] = {
                    y: float(r[f"FY{y % 100}"]) for y in EXPLICIT if r[f"FY{y % 100}"] != ""
                }
    if not out:
        raise KeyError(f"no scenario called {name}")
    return out


def cost_of_capital(x: dict[str, float]) -> dict[str, float]:
    """Weighted average cost of capital from its parts."""
    equity = x["price"] * x["diluted_shares"]
    debt = x["debt"]
    sector_beta = x["sector_unlevered_beta"] * (1 + (1 - x["tax_rate"]) * debt / equity)
    beta = (x["observed_beta"] + sector_beta) / 2
    cost_equity = x["risk_free"] + beta * x["equity_risk_premium"]
    cost_debt = x["pre_tax_cost_of_debt"] * (1 - x["tax_rate"])
    weight_equity = equity / (equity + debt)
    return {
        "sector_beta": sector_beta,
        "beta": beta,
        "cost_equity": cost_equity,
        "cost_debt": cost_debt,
        "weight_equity": weight_equity,
        "wacc": weight_equity * cost_equity + (1 - weight_equity) * cost_debt,
    }


@dataclass
class Result:
    years: list[int]
    lines: dict[str, list[float]] = field(default_factory=dict)
    pv_flows: float = 0.0
    pv_terminal: float = 0.0
    enterprise: float = 0.0
    equity: float = 0.0
    per_share: float = 0.0
    wacc: float = 0.0


def run(
    scenario: str | dict[str, dict[int, float]] = "base",
    inputs: dict[str, float] | None = None,
    wacc: float | None = None,
    terminal_growth: float | None = None,
    shared_path: list[float] | None = None,
) -> Result:
    """Forecast FY2027 to FY2036 and discount to the valuation date.

    shared_path replaces the shared cost formula with fixed amounts. It answers the
    question of what happens if costs do not shrink when revenue does.
    """
    x = inputs or load_inputs()
    a = load_scenario(scenario) if isinstance(scenario, str) else scenario
    w = cost_of_capital(x)["wacc"] if wacc is None else wacc
    tg = a["terminal_growth"][2027]
    exit_growth = tg if terminal_growth is None else terminal_growth

    keys = [
        "customers_end", "customers_avg", "arpc", "online", "desktop", "gbs",
        "tt_units", "tt_per_unit", "turbotax", "credit_karma", "protax", "consumer",
        "mailchimp", "revenue", "revenue_ex_mc", "gbs_profit", "consumer_profit",
        "mailchimp_profit", "shared", "ebita", "ebita_margin", "tax", "nopat",
        "depreciation", "capex", "acquisitions", "loans", "loan_growth", "fcf", "t", "pv",
    ]
    L: dict[str, list[float]] = {k: [] for k in keys}

    cust, avg, arpc = x["customers_fy26"], (x["customers_fy25"] + x["customers_fy26"]) / 2, None
    online, desktop = x["online_fy26"], x["desktop_fy26"]
    arpc = online / avg
    units, tt = x["tt_units_fy26"], x["turbotax_fy26"]
    per_unit = tt / units
    ck, pro = x["credit_karma_fy26"], x["protax_fy26"]
    shared, loans = x["shared_cost_fy26"], x["loans_fy26"]
    gbs = online + desktop
    cons = tt + ck + pro
    prev_ex = gbs + cons
    gbs_g = cons_g = shared_g_last = 0.0

    for i, y in enumerate(YEARS):
        if y in EXPLICIT:
            new_cust = cust * (1 + a["online_customers_growth"][y])
            avg = (cust + new_cust) / 2
            cust = new_cust
            arpc *= 1 + a["online_arpc_growth"][y]
            online = avg * arpc
            desktop *= 1 + a["desktop_growth"][y]
            new_gbs = online + desktop
            units *= 1 + a["turbotax_units_growth"][y]
            per_unit *= 1 + a["turbotax_rev_per_unit_growth"][y]
            tt = units * per_unit
            ck *= 1 + a["credit_karma_growth"][y]
            pro *= 1 + a["protax_growth"][y]
            new_cons = tt + ck + pro
            gbs_g, cons_g = new_gbs / gbs - 1, new_cons / cons - 1
            gbs, cons = new_gbs, new_cons
            online_g = None
        else:
            k = (y - 2031) / 5
            gbs *= 1 + gbs_g + (tg - gbs_g) * k
            cons *= 1 + cons_g + (tg - cons_g) * k
            cust = avg = arpc = online = desktop = units = per_unit = tt = ck = pro = float("nan")

        last = min(y, 2031)
        mc = x["mailchimp_fy26"] * (1 + a["mailchimp_revenue_growth"][2027]) if y == 2027 else 0.0
        mc_profit = mc * a["mailchimp_direct_margin"][2027]
        ex = gbs + cons
        g = ex / prev_ex - 1
        if y == 2027:
            shared *= 1 + a["shared_cost_growth_fy27"][2027]
            mc_share = shared * mc / (ex + mc)
        else:
            base_cost = shared
            if y == 2028:
                base_cost -= mc_share * a["mailchimp_shared_cost_leaving"][2027]
            formula = a["shared_cost_fixed_growth"][last] + a["shared_cost_variable"][last] * g
            k = max(0, (y - 2031) / 5)
            shared = base_cost * (1 + (1 - k) * formula + k * g)

        if shared_path is not None:
            shared = shared_path[i]
        gp = gbs * a["gbs_direct_margin"][last]
        cp = cons * a["consumer_direct_margin"][last]
        ebita = gp + cp + mc_profit - shared
        tax = ebita * (x["tax_rate_fy27"] if y == 2027 else x["tax_rate"])
        revenue = ex + mc
        dep = revenue * x["depreciation_pct"]
        capex = revenue * x["capex_pct"]
        acq = revenue * x["acquisitions_pct"]
        # The loan book grows with QuickBooks revenue.
        new_loans = x["loans_fy26"] * gbs / (x["online_fy26"] + x["desktop_fy26"])
        loan_growth = new_loans - loans
        loans = new_loans
        fcf = ebita - tax + dep - capex - acq - loan_growth

        if y == 2027:
            # Q1 is already in the October 31, 2026 balance sheet.
            t = x["stub_midpoint_years"]
            rest = (ebita - x["q1_ebita"]) * (1 - x["tax_rate_fy27"])
            share = 1 - x["q1_revenue"] / revenue
            flow = rest + (dep - capex - acq) * share - (loans - x["loans_q1"])
        else:
            t = x["fy28_midpoint_years"] + (y - 2028)
            flow = fcf
        row = dict(
            customers_end=cust, customers_avg=avg, arpc=arpc, online=online, desktop=desktop,
            gbs=gbs, tt_units=units, tt_per_unit=per_unit, turbotax=tt, credit_karma=ck,
            protax=pro, consumer=cons, mailchimp=mc, revenue=revenue, revenue_ex_mc=ex,
            gbs_profit=gp, consumer_profit=cp, mailchimp_profit=mc_profit, shared=shared,
            ebita=ebita, ebita_margin=ebita / revenue, tax=tax, nopat=ebita - tax,
            depreciation=dep, capex=capex, acquisitions=acq, loans=loans,
            loan_growth=loan_growth, fcf=flow, t=t, pv=flow / (1 + w) ** t,
        )
        for key in keys:
            L[key].append(row[key])
        prev_ex = ex

    # Terminal year: every line grows at the exit rate from FY2036.
    r36, e36 = L["revenue"][-1], L["ebita"][-1]
    f37 = (
        e36 * (1 + exit_growth) * (1 - x["tax_rate"])
        + r36 * (1 + exit_growth) * (x["depreciation_pct"] - x["capex_pct"] - x["acquisitions_pct"])
        - L["loans"][-1] * exit_growth
    )
    tv = f37 / (w - exit_growth)
    res = Result(YEARS, L, wacc=w)
    res.pv_flows = sum(L["pv"])
    res.pv_terminal = tv / (1 + w) ** L["t"][-1]
    res.enterprise = res.pv_flows + res.pv_terminal
    res.equity = res.enterprise + x["cash_and_investments"] - x["debt"] + x["mailchimp_proceeds"]
    res.per_share = res.equity / x["diluted_shares"]
    return res
