"""Numbers quoted in the text must match the model, and the text must follow the house style."""
import re

import pandas as pd
import pytest

import analysis as an
from model import ROOT, cost_of_capital, load_inputs, run

PAGES = sorted(ROOT.glob("*.qmd"))
RAW = {p.name: re.sub(r"\s+", " ", p.read_text(encoding="utf-8")) for p in PAGES}
TEXT = {k: re.sub(r"\[([^\]]+)\]\(http[^)]+\)", r"\1", v) for k, v in RAW.items()}  # web links reduced to their words


def quotes():
    v, x = an.scenario_values(), load_inputs()
    b, bear = run("base").lines, run("bear").lines
    one, hard = an.one_business_fails(), an.one_business_fails(costs_adjust=False)
    w = cost_of_capital(x)["wacc"]
    tt, qb = an.turbotax_split(), an.quickbooks_split()
    g = an.guidance_record(); g = g[g.comparable == "yes"].profit_vs_mid
    q = an.shared_costs().set_index("quarter")
    cash = an.cash_quality().loc["FY2026"]
    cap = x["price"] * x["diluted_shares"]
    irs = pd.read_csv(an.DATA / "irs_efile.csv").set_index("season").self_prepared_efiled
    no_growth = an.steady_value(0, w, 0)
    qb_mult = (cap + x["debt"] - x["cash_and_investments"] - x["mailchimp_proceeds"] - 8.14 * an.parts().after_tax["Consumer"]) / an.parts().after_tax["QuickBooks"]
    i = "index.qmd"
    gap = lambda k: 1 - bear[k][4] / b[k][4]
    return [
        (i, f"{gap('gbs'):.0%} to {gap('consumer'):.0%} below my base case"),
        (i, f"Base case ${v['base']:.0f}, bear ${v['bear']:.0f}, bull ${v['bull']:.0f}"),
        (i, f"weighted value about ${an.expected_value():.0f}"),
        (i, f"still worth about ${one['Consumer']:.0f}"),
        (i, f"they are worth about ${one['QuickBooks']:.0f}"),
        (i, f"become ${hard['Consumer']:.0f} and ${hard['QuickBooks']:.0f}"),
        (i, f"rose {irs[2026] / irs[2025] - 1:.1%} in the 2026 season to {irs[2026] / 1e6:.1f} million"),
        (i, f"TurboTax units fell {-tt['all_units'].volume[2026]:.1%}"),
        (i, f"about {an.metric('TurboTax Online paying units growth')[2026]:.0%} in fiscal 2026, after about {an.metric('TurboTax Online paying units growth')[2025]:.0%}"),
        (i, f"Paid online customers grew {qb.volume[2026]:.0%} in fiscal 2026, down from {qb.volume[2025]:.0%}"[:46]),
        (i, f"by {g.min():.1%} to {g.max():.1%}"),
        (i, f"shared costs rose only {q.shared_growth['FY27 Q1']:.1%}"),
        (i, f"grew {8257 / 7381 - 1:.1%} in fiscal 2025 and {8961 / 8257 - 1:.1%} in fiscal 2026"),
        (i, f"yield of {cash.iloc[-1] / cap:.1%}, not {cash.iloc[0] / cap:.1%}"),
        (i, f"the price needs {an.implied_growth(w, 0):.1%} a year"),
        (i, f"worth about ${no_growth:.0f}. So {no_growth / x['price']:.0%}"),
        (i, f"about a {an.implied_bear_probability():.0%} chance"),
        (i, f"TurboTax revenue {1 - bear['turbotax'][3] / 4933:.0%} below"),
        (i, f"QuickBooks grows {(b['gbs'][2] / 11592) ** (1 / 3) - 1:.1%} a year"),
        (i, f"Consumer grows {(b['consumer'][2] / 8584) ** (1 / 3) - 1:.1%}"),
        (i, f"discount rate of {w:.1%}"),
        (i, f"values QuickBooks at {qb_mult:.1f} times"),
        (i, f"**{run('base').pv_terminal / run('base').enterprise:.0%} of base case business value"),
        (i, f"about {b['shared'][2] / b['shared'][1] - 1:.0%} in fiscal 2029"),
        ("summary.qmd", f"| 21,448 | {b['revenue'][0]:,.0f} | {b['revenue'][2]:,.0f} | {b['revenue'][4]:,.0f} |"),
        ("summary.qmd", f"| 6,879 | {b['ebita'][0]:,.0f} | {b['ebita'][2]:,.0f} | {b['ebita'][4]:,.0f} |"),
        ("summary.qmd", f"| 32.1% | {b['ebita_margin'][0]:.1%} | {b['ebita_margin'][2]:.1%} | {b['ebita_margin'][4]:.1%} |"),
        ("summary.qmd", f"about ${one['Consumer']:.0f}. If only QuickBooks does, they are worth about ${one['QuickBooks']:.0f}"),
        ("methodology.qmd", f"base value falls by ${v['base'] - an.tornado().set_index('driver').low['Mailchimp cost left behind, none or all']:.0f} a share"),
        ("forecast.qmd", f"uses ${b['ebita'][0]:,.0f} million"),
        (i, f"earns a {an.return_on_capital().roic['FY2026']:.0%} return on capital, up from {an.return_on_capital().roic['FY2024']:.0%} two years ago"),
        (i, f"intangibles make up {an.return_on_capital().purchased_share['FY2026']:.0%}"),
        (i, f"takes over bookkeeping, minus {-an.risk_effects().effect['R2']:.0f} dollars"),
        ("log.qmd", f"The full model gives ${v['base']:.0f}"),
    ]


@pytest.mark.parametrize("page, text", quotes())
def test_quoted_number_matches_model(page, text):
    assert text in TEXT[page]


def test_price_needs_a_discount_rate_of_12_to_13_percent():
    assert 0.12 < -an.solve(lambda w: run("base", wacc=-w).per_share, load_inputs()["price"], -0.20, -0.08) < 0.13


@pytest.mark.parametrize("page", [p.name for p in PAGES])
def test_no_long_dashes(page):
    assert not re.search("[\u2013\u2014]", TEXT[page])


@pytest.mark.parametrize("page", [p.name for p in PAGES])
def test_linked_files_exist(page):
    targets = re.findall(r"\]\((?!http)([^)#]+)\)|include ([^ ]+) >", TEXT[page])
    for a, b in targets:
        assert (ROOT / (a or b)).exists(), a or b
