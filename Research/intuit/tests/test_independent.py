"""A third valuation, written as arrays, that shares no code with src/model.py.

It reads the same input files. Agreement shows the arithmetic is right. It does not
show that the assumptions are right.
"""
import numpy as np
import pandas as pd
import pytest

from model import ROOT, run

YEARS = ["FY27", "FY28", "FY29", "FY30", "FY31"]


def value(case: str) -> float:
    i = pd.read_csv(ROOT / "data" / "valuation_inputs.csv").set_index("name").value.astype(float)
    table = pd.read_csv(ROOT / "data" / "assumptions.csv").set_index(["scenario", "driver"])[YEARS].astype(float)
    path = lambda driver: table.loc[(case, driver)].to_numpy()
    first = lambda driver: path(driver)[0]
    grow = lambda *drivers: np.cumprod(np.prod([1 + path(d) for d in drivers], axis=0))
    hold = lambda driver: np.append(path(driver), np.repeat(path(driver)[-1], 5))
    exit_growth = first("terminal_growth")

    def fade(sales):
        steps = np.linspace(sales[-1] / sales[-2] - 1, exit_growth, 6)[1:]
        return np.append(sales, sales[-1] * np.cumprod(1 + steps))

    # Discount rate
    equity, keep = i.price * i.diluted_shares, 1 - i.tax_rate
    beta = np.mean([i.observed_beta, i.sector_unlevered_beta * (1 + keep * i.debt / equity)])
    rate = (equity * (i.risk_free + beta * i.equity_risk_premium) + i.debt * i.pre_tax_cost_of_debt * keep) / (equity + i.debt)

    # Revenue
    closing = i.customers_fy26 * grow("online_customers_growth")
    average = (closing + np.append(i.customers_fy26, closing[:-1])) / 2
    spend = i.online_fy26 / np.mean([i.customers_fy25, i.customers_fy26])
    quickbooks = fade(average * spend * grow("online_arpc_growth") + i.desktop_fy26 * grow("desktop_growth"))
    consumer = fade(
        i.turbotax_fy26 * grow("turbotax_units_growth", "turbotax_rev_per_unit_growth")
        + i.credit_karma_fy26 * grow("credit_karma_growth") + i.protax_fy26 * grow("protax_growth")
    )
    core = quickbooks + consumer
    mailchimp = i.mailchimp_fy26 * (1 + first("mailchimp_revenue_growth"))
    revenue = core + np.append(mailchimp, np.zeros(9))

    # Shared costs, then profit
    shared = [i.shared_cost_fy26 * (1 + first("shared_cost_growth_fy27"))]
    leaving = shared[0] * mailchimp / revenue[0] * first("mailchimp_shared_cost_leaving")
    fixed, variable = path("shared_cost_fixed_growth")[1], path("shared_cost_variable")[1]
    for n, g in enumerate(core[1:] / core[:-1] - 1):
        weight = max(0, n - 3) / 5
        start = shared[-1] - (leaving if n == 0 else 0)
        shared.append(start * (1 + (1 - weight) * (fixed + variable * g) + weight * g))
    profit = quickbooks * hold("gbs_direct_margin") + consumer * hold("consumer_direct_margin") - np.array(shared)
    profit[0] += mailchimp * first("mailchimp_direct_margin")

    # Cash flow and value
    net = i.depreciation_pct - i.capex_pct - i.acquisitions_pct
    loans = i.loans_fy26 * quickbooks / (i.online_fy26 + i.desktop_fy26)
    cash = profit * keep + revenue * net - np.diff(np.append(i.loans_fy26, loans))
    cash[0] = (profit[0] - i.q1_ebita) * (1 - i.tax_rate_fy27) + (revenue[0] - i.q1_revenue) * net - (loans[0] - i.loans_q1)
    when = np.append(i.stub_midpoint_years, i.fy28_midpoint_years + np.arange(9))
    after = ((profit[-1] * keep + revenue[-1] * net) * (1 + exit_growth) - loans[-1] * exit_growth) / (rate - exit_growth)
    business = (cash / (1 + rate) ** when).sum() + after / (1 + rate) ** when[-1]
    return (business + i.cash_and_investments + i.mailchimp_proceeds - i.debt) / i.diluted_shares


@pytest.mark.parametrize("case", ["bear", "base", "bull"])
def test_third_valuation_agrees(case):
    assert value(case) == pytest.approx(run(case).per_share, abs=0.005)
