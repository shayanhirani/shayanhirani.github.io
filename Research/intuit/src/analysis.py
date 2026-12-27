"""Questions the report asks of the valuation engine and of the historical data."""
from __future__ import annotations

import copy

import pandas as pd

from model import ROOT, SCENARIOS, YEARS, cost_of_capital, load_inputs, load_scenario, run

DATA = ROOT / "data"
PROBABILITY = {"bear": 0.35, "base": 0.45, "bull": 0.20}


def solve(f, target: float, low: float, high: float, steps: int = 100) -> float:
    """Bisection for a function that rises with its argument."""
    if not f(low) <= target <= f(high):
        raise ValueError("target is outside the search range")
    for _ in range(steps):
        mid = (low + high) / 2
        low, high = (mid, high) if f(mid) < target else (low, mid)
    return (low + high) / 2


# ---------------------------------------------------------------- history

def growth_split(value: pd.Series, volume: pd.Series) -> pd.DataFrame:
    """Split revenue growth into volume and revenue per unit.

    (1 + volume growth) x (1 + rate growth) = 1 + revenue growth, so the small
    cross term is reported on its own instead of being hidden in one side.
    """
    rate = value / volume
    out = pd.DataFrame({
        "volume": volume.pct_change(),
        "rate": rate.pct_change(),
        "revenue": value.pct_change(),
    })
    out["cross"] = out.volume * out.rate
    return out.dropna()


def metric(name: str) -> pd.Series:
    d = pd.read_csv(DATA / "operating_metrics.csv").set_index("metric")
    s = d.loc[name, [c for c in d.columns if c.startswith("FY")]].astype(float).dropna()
    s.index = [int(c[2:]) for c in s.index]
    return s


def turbotax_split() -> dict[str, pd.DataFrame]:
    revenue, units = metric("TurboTax revenue"), metric("TurboTax US units")
    units = units[revenue.index]
    paying = units - metric("TurboTax customers who pay nothing")
    return {"all_units": growth_split(revenue, units), "paying_units": growth_split(revenue, paying)}


def quickbooks_split() -> pd.DataFrame:
    """Uses average customers, the same basis Intuit uses for revenue per customer."""
    end = metric("Online paid customers")
    average = ((end + end.shift(1)) / 2).dropna()
    return growth_split(metric("Online Ecosystem revenue")[average.index], average)


def quickbooks_growth() -> dict[str, float]:
    """Split FY2026 Online growth between mid-market customers and everyone else.

    Mid-market revenue is rounded by Intuit to the nearest $0.1 billion, so the parts are approximate.
    """
    q = pd.read_csv(DATA / "quickbooks_economics.csv").set_index("metric")
    mid, mid_growth = q.loc["Mid-market customers"], q.loc["Mid-market customer growth"]
    mid_end = pd.Series({2024: mid.FY2025 / (1 + mid_growth.FY2025), 2025: mid.FY2025, 2026: mid.FY2026}).astype(float) / 1000
    rest_end = metric("Online paid customers") - mid_end
    online = metric("Online Ecosystem revenue")
    mid_now = float(q.loc["Mid-market revenue", "FY2026"])
    mid_before = mid_now / (1 + float(q.loc["Mid-market revenue growth", "FY2026"]))
    rest_now, rest_before = online[2026] - mid_now, online[2025] - mid_before
    avg_now, avg_before = (rest_end[2026] + rest_end[2025]) / 2, (rest_end[2025] + rest_end[2024]) / 2
    more_customers = rest_before * (avg_now / avg_before - 1)
    return {
        "total": online[2026] - online[2025], "mid_market": mid_now - mid_before,
        "rest_customers": more_customers, "rest_rate": rest_now - rest_before - more_customers,
        "rest_customer_growth": avg_now / avg_before - 1,
        "rest_rate_growth": (rest_now / avg_now) / (rest_before / avg_before) - 1,
        "rest_per_customer": rest_now / avg_now, "rest_average": avg_now,
        "mid_share_of_customers": mid_end[2026] / metric("Online paid customers")[2026],
        "mid_share_of_revenue": mid_now / online[2026],
        "mid_per_customer": mid_now / ((mid_end[2026] + mid_end[2025]) / 2),
    }


def customer_value(retention: float, wacc: float | None = None) -> float:
    """Direct profit from one online customer until they leave, in today's dollars.

    Revenue per customer stays at the FY2026 level. Shared costs and the cost of winning
    the customer are left out, because Intuit does not publish either by business.
    """
    w = cost_of_capital(load_inputs())["wacc"] if wacc is None else wacc
    seg = pd.read_csv(DATA / "segments_annual.csv").set_index(["fiscal_year", "segment"]).loc[(2026, "Global Business Solutions")]
    profit = metric("Online Ecosystem revenue per customer")[2026] * seg.operating_income / seg.revenue
    return profit / (1 - retention / (1 + w))


def rest_rate_needed(mid_revenue_growth: float = 0.20, mid_customer_growth: float = 0.15) -> float:
    """Yearly growth in revenue per smaller customer to FY2031 that the base case needs."""
    g, b = quickbooks_growth(), run("base").lines
    mid_avg = 0.449 * (1 + mid_customer_growth) ** 4 * (2 + mid_customer_growth) / 2
    rest = (b["online"][4] - 1600 * (1 + mid_revenue_growth) ** 5) / (b["customers_avg"][4] - mid_avg)
    return (rest / g["rest_per_customer"]) ** 0.2 - 1


def guidance_record() -> pd.DataFrame:
    g = pd.read_csv(DATA / "guidance_history.csv")
    g["revenue_vs_mid"] = g.revenue_actual / ((g.revenue_low + g.revenue_high) / 2) - 1
    g["profit_vs_mid"] = g.profit_actual / ((g.profit_low + g.profit_high) / 2) - 1
    g["revenue_beat"] = g.revenue_actual > g.revenue_high
    g["profit_beat"] = g.profit_actual > g.profit_high
    return g


def shared_costs() -> pd.DataFrame:
    """Costs Intuit does not assign to a segment, including stock compensation."""
    q = pd.read_csv(DATA / "segments_quarterly.csv")
    q["shared"] = q.gbs_profit + q.consumer_profit + q.mailchimp_profit - q.adjusted_operating_income
    q["shared_growth"] = q.shared.pct_change(4)
    q["revenue_growth"] = q.total_revenue.pct_change(4)
    return q


def cash_quality() -> pd.DataFrame:
    c = pd.read_csv(DATA / "cash_flow.csv").set_index("line").T
    out = pd.DataFrame({
        "Free cash flow as companies usually report it": c["Cash from operations"] + c["Capital expenditure"],
        "Less stock compensation": -c["Stock compensation"],
        "Less deferred tax benefit (add back if negative)": -c["Deferred income taxes"],
        "Less loans made, net": c["Loans made net of repayments and sales"],
    })
    out["Cash earnings after these costs"] = out.sum(axis=1)
    return out


# --------------------------------------------------------------- valuation

def scenario_values() -> dict[str, float]:
    return {s: run(s).per_share for s in SCENARIOS}


def expected_value() -> float:
    v = scenario_values()
    return sum(PROBABILITY[s] * v[s] for s in SCENARIOS)


def implied_bear_probability() -> float:
    """Probability of the bear case at which the expected value equals the price.

    The base and bull weights keep their 45 to 20 ratio.
    """
    v, price = scenario_values(), load_inputs()["price"]
    other = (PROBABILITY["base"] * v["base"] + PROBABILITY["bull"] * v["bull"]) / (
        PROBABILITY["base"] + PROBABILITY["bull"]
    )
    return (other - price) / (other - v["bear"])


def steady_value(g: float, w: float, tg: float, margin: float | None = None) -> float:
    """Value per share if revenue grows at g every year from FY2028 to FY2036.

    FY2027 is the base case. The margin stays at the base case FY2028 level, which
    already leaves out Mailchimp. After FY2036 cash flow grows at tg.
    """
    x, base = load_inputs(), run("base")
    revenue = base.lines["revenue_ex_mc"][0]
    loans = base.lines["loans"][0]
    m = base.lines["ebita_margin"][1] if margin is None else margin
    net = x["depreciation_pct"] - x["capex_pct"] - x["acquisitions_pct"]
    pv = base.lines["fcf"][0] / (1 + w) ** x["stub_midpoint_years"]
    for i in range(1, len(YEARS)):
        revenue *= 1 + g
        flow = revenue * (m * (1 - x["tax_rate"]) + net) - loans * g
        loans *= 1 + g
        t = x["fy28_midpoint_years"] + i - 1
        pv += flow / (1 + w) ** t
    last = revenue * (1 + tg) * (m * (1 - x["tax_rate"]) + net) - loans * tg
    pv += last / (w - tg) / (1 + w) ** t
    equity = pv + x["cash_and_investments"] - x["debt"] + x["mailchimp_proceeds"]
    return equity / x["diluted_shares"]


def implied_growth(w: float, tg: float, margin: float | None = None) -> float:
    return solve(lambda g: steady_value(g, w, tg, margin), load_inputs()["price"], -0.30, 0.30)


FY2026_MARGIN = 6879 / 21448
MARGINS = (None, FY2026_MARGIN, 0.30, 0.25)


def implied_growth_by_margin(terminal=(0.0, 0.02, 0.03)) -> pd.DataFrame:
    """Growth the price needs at each margin. None is the base case margin."""
    w = cost_of_capital(load_inputs())["wacc"]
    base = run("base").lines["ebita_margin"][1]
    return pd.DataFrame({base if m is None else m: {tg: implied_growth(w, tg, m) for tg in terminal} for m in MARGINS}).T


WEIGHTS = ((0.35, 0.45, 0.20), (0.25, 0.50, 0.25), (0.45, 0.40, 0.15), (0.50, 0.40, 0.10), (0.60, 0.30, 0.10))


def other_weights() -> list[tuple]:
    """Weighted value for other bear, base and bull probabilities."""
    v = scenario_values()
    return [(*p, sum(a * v[s] for a, s in zip(p, SCENARIOS))) for p in WEIGHTS]


def implied_growth_table(waccs=(0.09, None, 0.105), terminal=(0.0, 0.01, 0.02, 0.03)) -> pd.DataFrame:
    base_w = cost_of_capital(load_inputs())["wacc"]
    rows = {}
    for w in waccs:
        w = base_w if w is None else w
        rows[w] = {tg: implied_growth(w, tg) for tg in terminal}
    return pd.DataFrame(rows).T


def tornado() -> pd.DataFrame:
    """Change one base case input at a time."""
    x = load_inputs()
    w0 = cost_of_capital(x)["wacc"]
    explicit = [2028, 2029, 2030, 2031]

    def shift(changes: dict[str, float]) -> float:
        a = copy.deepcopy(load_scenario("base"))
        for driver, d in changes.items():
            years = a[driver].keys() if len(a[driver]) == 1 else explicit
            for y in years:
                a[driver][y] += d
        return run(a).per_share

    def fy27_profit(change: float) -> float:
        base = run("base")
        a = copy.deepcopy(load_scenario("base"))
        a["shared_cost_growth_fy27"][2027] -= change * base.lines["ebita"][0] / x["shared_cost_fy26"]
        return run(a).per_share

    rows = [
        ("QuickBooks revenue per customer growth, 3 points a year",
         shift({"online_arpc_growth": -0.03}), shift({"online_arpc_growth": 0.03})),
        ("Discount rate, 1 point", run("base", wacc=w0 + 0.01).per_share, run("base", wacc=w0 - 0.01).per_share),
        ("FY2027 operating income, 5%", fy27_profit(-0.05), fy27_profit(0.05)),
        ("Shared cost growth, 1 point a year",
         shift({"shared_cost_fixed_growth": 0.01}), shift({"shared_cost_fixed_growth": -0.01})),
        ("QuickBooks customer growth, 2 points a year",
         shift({"online_customers_growth": -0.02}), shift({"online_customers_growth": 0.02})),
        ("Growth after FY2036, 1 point",
         run("base", terminal_growth=0.02).per_share, run("base", terminal_growth=0.04).per_share),
        ("TurboTax units, 3 points a year",
         shift({"turbotax_units_growth": -0.03}), shift({"turbotax_units_growth": 0.03})),
        ("Credit Karma growth, 5 points a year",
         shift({"credit_karma_growth": -0.05}), shift({"credit_karma_growth": 0.05})),
        ("Mailchimp cost left behind, none or all",
         shift({"mailchimp_shared_cost_leaving": -0.5}), shift({"mailchimp_shared_cost_leaving": 0.5})),
    ]
    d = pd.DataFrame(rows, columns=["driver", "low", "high"])
    d["range"] = d.high - d.low
    return d.sort_values("range", ascending=False, ignore_index=True)


def parts(allocation: str = "revenue") -> pd.DataFrame:
    """FY2027 profit after tax for the two businesses Intuit keeps, shared cost allocated."""
    L = run("base").lines
    x = load_inputs()
    d = pd.DataFrame({
        "revenue": {"QuickBooks": L["gbs"][0], "Consumer": L["consumer"][0], "Mailchimp": L["mailchimp"][0]},
        "direct": {"QuickBooks": L["gbs_profit"][0], "Consumer": L["consumer_profit"][0],
                   "Mailchimp": L["mailchimp_profit"][0]},
    })
    key = d.revenue if allocation == "revenue" else d.direct
    d["shared"] = L["shared"][0] * key / key.sum()
    d["profit"] = d.direct - d.shared
    d["after_tax"] = d.profit * (1 - x["tax_rate"])
    rate = pd.read_csv(DATA / "statement_assumptions.csv").set_index("name").FY27.astype(float)
    interest = rate["interest_rate_debt"] * x["debt"] - rate["interest_rate_cash"] * x["cash_and_investments"]
    d["earnings"] = d.after_tax - interest * (1 - x["tax_rate"]) * d.after_tax / d.after_tax.sum()
    return d


CONSUMER = ["turbotax_units_growth", "turbotax_rev_per_unit_growth", "credit_karma_growth", "protax_growth",
            "consumer_direct_margin"]
QUICKBOOKS = ["online_customers_growth", "online_arpc_growth", "desktop_growth", "gbs_direct_margin"]


def one_business_fails(costs_adjust: bool = True) -> dict[str, float]:
    """Base case value per share when only one business follows the bear case.

    Tax and long run growth stay at base. With costs_adjust, shared costs slow down as
    revenue does. Without it, they follow the base case in dollars, which is harsher.
    """
    path = None if costs_adjust else run("base").lines["shared"]
    bear, out = load_scenario("bear"), {}
    for name, drivers in (("Consumer", CONSUMER), ("QuickBooks", QUICKBOOKS), ("TurboTax revenue", CONSUMER[:2])):
        a = copy.deepcopy(load_scenario("base"))
        for d in drivers:
            a[d] = dict(bear[d])
        out[name] = run(a, shared_path=path).per_share
    return out


# ---------------------------------------------------------------- returns and rivals

COMMON_TAX = 0.25


def rivals() -> pd.DataFrame:
    """Growth, margin and return on capital, measured the same way for every company.

    Profit counts stock compensation as a cost and leaves out amortization of purchased
    assets and one time items. Capital is equity plus debt less cash and investments,
    averaged over the start and end of the year. One tax rate keeps the comparison even.
    """
    d = pd.read_csv(DATA / "peer_financials.csv").set_index("ticker")
    d["profit"] = d.reported_profit + d.amortization_added + d.other_added
    d["growth"] = d.revenue / d.revenue_prior - 1
    d["margin"] = d.profit / d.revenue
    d["capital"] = d.equity + d.debt - d.cash
    d["capital_prior"] = d.equity_prior + d.debt_prior - d.cash_prior
    d["roic"] = d.profit * (1 - COMMON_TAX) / ((d.capital + d.capital_prior) / 2)
    d["forward_pe"] = pd.read_csv(DATA / "peers.csv").set_index("ticker").forward_pe
    return d


def return_on_capital() -> pd.DataFrame:
    """Intuit's return on capital by year, with and without purchased goodwill and intangibles."""
    b = pd.read_csv(DATA / "balance_sheet.csv").set_index("line").T.astype(float)
    i = pd.read_csv(DATA / "income_statement.csv").set_index("line").T.astype(float)
    cash = b["Cash and equivalents"] + b["Investments"] + b["Long term investments"]
    d = pd.DataFrame({
        "after_tax": i["Adjusted operating income including stock compensation"] * (1 - COMMON_TAX),
        "capital": b["Stockholders equity"] + b["Short term debt"] + b["Long term debt"] - cash,
        "purchased": b["Goodwill"] + b["Acquired intangible assets"],
    })
    d["average"] = d.capital.rolling(2).mean()
    d["roic"] = d.after_tax / d.average
    d["purchased_share"] = d.purchased / d.capital
    return d


# ---------------------------------------------------------------- risks

def risk_effects() -> pd.DataFrame:
    """Dollar change in base value per share for each risk in data/risks.csv, one at a time."""
    x, base = load_inputs(), run("base").per_share
    t = tornado().set_index("driver").low
    one = one_business_fails()
    breach = copy.deepcopy(load_scenario("base"))
    for driver in ("online_customers_growth", "turbotax_units_growth"):
        breach[driver][2028] -= 0.05
    value = {
        "R1": t["QuickBooks revenue per customer growth, 3 points a year"],
        "R2": one["QuickBooks"],
        "R3": one["TurboTax revenue"],
        "R4": t["Shared cost growth, 1 point a year"],
        "R5": t["Discount rate, 1 point"],
        "R6": t["Credit Karma growth, 5 points a year"],
        "R7": base - (12_000 - x["mailchimp_proceeds"]) / x["diluted_shares"],
        "R8": run(breach).per_share,
        "R9": base - 141 / x["diluted_shares"],
    }
    d = pd.read_csv(DATA / "risks.csv").set_index("id")
    d["effect"] = pd.Series(value) - base
    return d
