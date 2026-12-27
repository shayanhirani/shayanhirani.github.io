"""Write the tables that the report pages include, so no table is typed by hand."""
from __future__ import annotations

import pandas as pd
from openpyxl import load_workbook

import analysis as an
from model import EXPLICIT, ROOT, SCENARIOS, cost_of_capital, load_inputs, run

OUT = ROOT / "tables"


def md(name: str, head: list[str], body: list[list[str]], align: str | None = None, widths: list[int] | None = None):
    """Files start with an underscore so Quarto does not publish them as pages.

    In wide tables Quarto sets column widths from the number of dashes under each heading.
    """
    align = align or "l" + "r" * (len(head) - 1)
    widths = widths or [3] * len(head)
    rule = ["-" * w + ":" if a == "r" else ":" + "-" * w for a, w in zip(align, widths)]
    text = "\n".join("| " + " | ".join(r) + " |" for r in [head, rule, *body])
    OUT.mkdir(exist_ok=True)
    (OUT / f"_{name}.md").write_text(text + "\n", encoding="utf-8")


n0 = lambda v: f"{v:,.0f}" if v >= 0 else f"({-v:,.0f})"
p0, p1 = (lambda v: f"{v:.0%}"), (lambda v: f"{v:.1%}")
usd = lambda v: f"${v:,.0f}"


def main():
    x, res = load_inputs(), {s: run(s) for s in SCENARIOS}
    price = x["price"]
    cagr = lambda r, k: (r.lines[k][4] / r.lines[k][0]) ** 0.25 - 1

    md("scenarios", ["", "Bear", "Base", "Bull"], [
        ["Value per share"] + [f"**{usd(res[s].per_share)}**" for s in SCENARIOS],
        ["Against the $278 price"] + [f"{res[s].per_share / price - 1:+.0%}" for s in SCENARIOS],
        ["My probability"] + [p0(an.PROBABILITY[s]) for s in SCENARIOS],
        ["QuickBooks segment growth, FY2027 to FY2031, a year"] + [p1(cagr(res[s], "gbs")) for s in SCENARIOS],
        ["TurboTax growth, FY2027 to FY2031, a year"] + [p1(cagr(res[s], "turbotax")) for s in SCENARIOS],
        ["Adjusted margin, FY2031"] + [p1(res[s].lines["ebita_margin"][4]) for s in SCENARIOS],
        ["Long run growth after FY2036"] + [p1(an.load_scenario(s)["terminal_growth"][2027]) for s in SCENARIOS],
    ], widths=[52, 16, 16, 16])

    b = res["base"].lines
    row = lambda label, k, f: [label] + [f(v) for v in b[k][:5]]
    md("forecast", ["$ millions", *[f"FY{y}E" for y in EXPLICIT]], [
        row("QuickBooks Online ecosystem", "online", n0), row("QuickBooks Desktop ecosystem", "desktop", n0),
        row("TurboTax", "turbotax", n0), row("Credit Karma", "credit_karma", n0), row("ProTax", "protax", n0),
        row("Mailchimp", "mailchimp", n0), row("**Revenue**", "revenue", n0),
        row("Direct profit, QuickBooks", "gbs_profit", n0), row("Direct profit, Consumer", "consumer_profit", n0),
        row("Direct profit, Mailchimp", "mailchimp_profit", n0), row("Shared costs", "shared", lambda v: n0(-v)),
        row("**Adjusted operating income**", "ebita", n0), row("Margin", "ebita_margin", p1),
    ], widths=[40, 12, 12, 12, 12, 12])

    book = load_workbook(ROOT / "model" / "intuit_model.xlsx", data_only=True)["Income"]
    eps = next([c.value for c in r[4:10]] for r in book.iter_rows() if r[0].value == "Diluted EPS ($)")
    actual = dict(gbs=11592, consumer=8584, mailchimp=1272, revenue=21448, ebita=6879)
    bn = lambda label, k: [label] + [f"{v / 1000:.1f}" for v in [actual[k], *b[k][:5]]]
    growth = [v / u - 1 for u, v in zip([18831, actual["revenue"], *b["revenue"]], [actual["revenue"], *b["revenue"][:5]])]
    md("forecast_short", ["$ billions", "FY2026A", *[f"FY{y}E" for y in EXPLICIT]], [
        bn("QuickBooks and related services", "gbs"), bn("Consumer", "consumer"), bn("Mailchimp", "mailchimp"),
        bn("**Revenue**", "revenue"), ["Growth"] + [p0(v) for v in growth],
        bn("**Adjusted operating income**", "ebita"),
        ["Margin"] + [p0(m) for m in [actual["ebita"] / actual["revenue"], *b["ebita_margin"][:5]]],
        ["Earnings per share, $"] + ([f"{v:.1f}" for v in eps] if None not in eps else ["see workbook"] * 6),
    ], widths=[40, 12, 12, 12, 12, 12, 12])

    inc = pd.read_csv(an.DATA / "income_statement.csv").set_index("line").astype(float)
    cash = an.cash_quality()
    Y = ["FY2023", "FY2024", "FY2025", "FY2026"]
    rev, adj = inc.loc["Total revenue", Y], inc.loc["Adjusted operating income including stock compensation", Y]
    b1 = lambda label, s: [label] + [f"{v / 1000:.1f}" for v in s]
    md("history", ["$ billions", *Y], [
        b1("Revenue", rev), ["Growth"] + [p0(v) for v in [14368 / 12726 - 1, *rev.pct_change().dropna()]],
        b1("Adjusted operating income", adj), ["Margin"] + [p1(v) for v in adj / rev],
        b1("Net income", inc.loc["Net income", Y]), ["Earnings per share, $"] + [f"{v:.2f}" for v in inc.loc["Diluted EPS", Y]],
        b1("Free cash flow, as usually reported", cash.loc[Y].iloc[:, 0]), b1("Free cash flow, after adjustments below", cash.loc[Y].iloc[:, -1]),
    ], widths=[40, 12, 12, 12, 12])

    keep = [0.80, 0.83, 0.86, 0.90]
    md("customer_value", ["Annual retention", "Implied customer life", "Lifetime value", "Against 83%"], [
        [p0(k), f"{1 / (1 - k):.0f} years", f"${round(an.customer_value(k), -2):,.0f}", "" if k == 0.83 else f"{an.customer_value(k) / an.customer_value(0.83) - 1:+.0%}"] for k in keep])

    r = res["base"]
    reinvest = [b["acquisitions"][i] + b["capex"][i] - b["depreciation"][i] + b["loan_growth"][i] for i in range(10)]
    md("cash_to_value", ["Fiscal year", "Adjusted operating income", "Tax", "Reinvestment", "Free cash flow", "Discount factor", "Present value"], [
        [str(y), n0(b["ebita"][i]), n0(-b["tax"][i]), n0(-reinvest[i]), n0(b["fcf"][i]), f"{b['pv'][i] / b['fcf'][i]:.3f}", n0(b["pv"][i])]
        for i, y in enumerate(r.years)])
    md("value_per_share", ["Step", "$ millions"], [
        ["Present value of free cash flow, fiscal 2027 to 2036", n0(r.pv_flows)],
        ["Present value of terminal value, 3% growth", n0(r.pv_terminal)],
        ["**Enterprise value**", n0(r.enterprise)],
        ["Plus cash and investments", n0(x["cash_and_investments"])], ["Less debt", n0(-x["debt"])],
        ["Plus Mailchimp sale proceeds", n0(x["mailchimp_proceeds"])], ["**Equity value**", n0(r.equity)],
        ["Diluted shares, millions", f"{x['diluted_shares']:,.1f}"], ["**Value per share**", f"${r.per_share:.2f}"]])

    t = an.implied_growth_table()
    md("implied_growth", ["Discount rate", *[f"{p0(c)} after 2036" for c in t.columns]],
       [[p1(w)] + [p1(v) for v in r] for w, r in zip(t.index, t.values)], "r" * 5)

    t = an.implied_growth_by_margin()
    names = ["34.9%, my base case", "32.1%, earned in fiscal 2026", "30%", "25%"]
    assert p1(t.index[0]) == "34.9%" and p1(t.index[1]) == "32.1%"
    md("implied_margin", ["Margin after fiscal 2027", *[f"Then {p0(c)} a year" if c else "Then no growth" for c in t.columns]],
       [[n] + [p1(v) for v in r] for n, r in zip(names, t.values)])

    md("weights", ["Bear", "Base", "Bull", "Weighted value", "Against the price"],
       [[p0(a), p0(b), p0(c), usd(v), f"{v / price - 1:+.0%}"] for a, b, c, v in an.other_weights()], "r" * 5)

    g = an.guidance_record()
    md("guidance", ["Year", "Revenue guided", "Actual", "Gap to midpoint", "Profit guided", "Actual", "Gap to midpoint"], [
        [f"FY{r.fiscal_year}" + ("" if r.comparable == "yes" else "*"), f"{r.revenue_low:,} to {r.revenue_high:,}", f"{r.revenue_actual:,}",
         f"{r.revenue_vs_mid:+.1%}", f"{r.profit_low:,} to {r.profit_high:,}", f"{r.profit_actual:,}", f"{r.profit_vs_mid:+.1%}"]
        for r in g.itertuples()])

    c = an.cash_quality()
    md("cash_quality", ["$ millions", *c.index], [[k] + [n0(v) for v in c[k]] for k in c.columns])

    tt, qb = an.turbotax_split(), an.quickbooks_split()
    split = [["TurboTax, all units", tt["all_units"]], ["TurboTax, paying units only (approximate)", tt["paying_units"]], ["QuickBooks Online", qb]]
    md("growth_split", ["", "Year", "Volume", "Revenue per unit", "Revenue"],
       [[k, f"FY{y}", p1(r.volume), p1(r.rate), p1(r.revenue)] for k, d in split for y, r in d.iterrows()], "llrrr")

    k = cost_of_capital(x)
    md("cost_of_capital", ["Input", "Value", "Where it comes from"], [
        ["Risk free rate", f"{x['risk_free']:.2%}", "Ten year Treasury yield"],
        ["Intuit's own beta", f"{x['observed_beta']:.2f}", "StockAnalysis"],
        ["Software sector beta, adjusted for Intuit's debt", f"{k['sector_beta']:.2f}", "Damodaran, January 2026"],
        ["Beta used", f"{k['beta']:.2f}", "Average of the two"],
        ["Equity risk premium", f"{x['equity_risk_premium']:.2%}", "Damodaran, December 1, 2026"],
        ["Cost of equity", f"{k['cost_equity']:.1%}", "Calculated"],
        ["Cost of debt after tax", f"{k['cost_debt']:.1%}", "5.5% coupon on 2036 notes, 25% tax"],
        ["Equity share of capital", f"{k['weight_equity']:.1%}", "Market value"],
        ["**Discount rate**", f"**{k['wacc']:.1%}**", "Weighted average"],
    ], "lrl", [45, 12, 43])

    f = pd.read_csv(an.DATA / "forecasts.csv")
    month = lambda s: pd.Timestamp(s).strftime("%B %Y")
    fmt = lambda r, v: p1(v) if r.metric == "fraction" else (f"{v:.2f}m" if r.metric == "millions" else f"{v:,.0f}")
    md("forecasts", ["", "Claim", "Due", "My number", "Benchmark", "Probability", "Result"], [
        [r.id, r.claim, month(r.result_due), fmt(r, r.forecast), fmt(r, r.benchmark), p0(r.probability),
         "Open" if pd.isna(r.outcome) else ("Right" if r.outcome else "Wrong")] for r in f.itertuples()], "lllrrrl", [4, 40, 14, 12, 12, 12, 8])

    pa = an.parts()
    md("parts", ["FY2027, $ millions", *pa.index], [
        [label] + [n0(v) for v in pa[k]] for label, k in
        [("Revenue", "revenue"), ("Direct profit", "direct"), ("Shared cost, by revenue", "shared"), ("Profit after shared cost", "profit"), ("Profit after tax", "after_tax"), ("Earnings after net interest", "earnings")]])

    r = an.rivals()
    md("rivals", ["Company", "Revenue, $ billions", "Growth", "Margin", "Return on capital", "Forward P/E"], [
        [n.company, f"{n.revenue / 1000:,.1f}", p1(n.growth), p1(n.margin), "not meaningful" if n.Index == "HRB" else p0(n.roic), f"{n.forward_pe:.1f}x"]
        for n in r.itertuples()], widths=[18, 18, 12, 12, 20, 14])

    c = an.return_on_capital()
    years = [y for y in c.index]
    md("return_on_capital", ["$ millions", *years], [
        ["Adjusted profit after 25% tax"] + [n0(c.after_tax[y]) for y in years],
        ["Capital at year end"] + [n0(c.capital[y]) for y in years],
        ["Goodwill and purchased intangibles"] + [n0(c.purchased[y]) for y in years],
        ["Return on average capital"] + ["" if pd.isna(c.roic[y]) else p1(c.roic[y]) for y in years]], widths=[40, 15, 15, 15, 15])

    e = an.risk_effects()
    money = lambda v: f"-${-v:,.0f}" if v <= -1 else "less than $1"
    md("risks", ["Risk", "Likelihood", "What I test", "Effect", "What to watch"],
       [[n.risk, n.likelihood, n.test, money(n.effect), n.what_to_watch] for n in e.itertuples()], "lllrl", [26, 12, 32, 9, 26])

    cap = price * x["diluted_shares"] / 1000
    md("snapshot", ["Exchange and ticker", "Industry", "Price", "Market value", "52 week range", "Base value", "Upside"], [
        ["NASDAQ: INTU", "Application software", f"${price:.2f}", f"${cap:,.1f} billion", "$253 to $681", usd(res["base"].per_share), f"{res['base'].per_share / price - 1:+.0%}"]],
       "lllllll", [17, 17, 11, 16, 16, 12, 11])

    s = pd.read_csv(an.DATA / "sources.csv").dropna(subset=["url"])
    md("sources", ["Source", "Publisher", "Published"], [[f"[{r.title}]({r.url})", r.publisher, r.published] for r in s.itertuples()], "lll", [60, 25, 15])

    a = pd.read_csv(an.DATA / "assumptions.csv")
    from build_workbook import NICE
    a = a[a.scenario == "base"]
    span = lambda r: ", ".join(p1(getattr(r, f"FY{y % 100}")) if r.unit == "fraction" else f"{getattr(r, f'FY{y % 100}'):.2f}"
                               for y in EXPLICIT if pd.notna(getattr(r, f"FY{y % 100}")))
    md("assumptions", ["Base case driver", "FY2027 to FY2031", "Basis"], [[NICE[r.driver], span(r), r.basis] for r in a.itertuples()], "lll", [30, 25, 55])
    print(f"wrote {len(list(OUT.glob('_*.md')))} tables")


if __name__ == "__main__":
    main()
