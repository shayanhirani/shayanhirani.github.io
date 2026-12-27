"""Draw every figure in the report from the data folder and the model."""
from __future__ import annotations

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from matplotlib.ticker import FuncFormatter

import analysis as an
from model import ROOT, YEARS, load_inputs, run

FIG = ROOT / "figures"
BLUE, ORANGE, AQUA = "#257de0", "#f47230", "#00b894"
INK, MUTED, GRID, SOFT = "#191919", "#5f5f5f", "#e4e4e4", "#b9b9b9"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Segoe UI", "Inter", "Arial", "DejaVu Sans"],
    "font.size": 10.5, "text.color": INK, "axes.labelcolor": MUTED,
    "xtick.color": MUTED, "ytick.color": MUTED, "axes.edgecolor": GRID,
    "axes.spines.top": False, "axes.spines.right": False, "axes.spines.left": False,
    "axes.grid": True, "axes.axisbelow": True, "grid.color": GRID, "grid.linewidth": 0.8,
    "xtick.major.size": 0, "ytick.major.size": 0, "figure.facecolor": "white",
    "axes.titlesize": 11, "axes.titleweight": "bold", "axes.titlelocation": "left",
    "legend.frameon": False,
})
pct = FuncFormatter(lambda v, _: f"{v:.0%}")
usd = FuncFormatter(lambda v, _: f"${v:,.0f}")


def save(fig, name: str):
    FIG.mkdir(exist_ok=True)
    fig.savefig(FIG / f"{name}.png", dpi=180, bbox_inches="tight", pad_inches=0.15)
    plt.close(fig)


def label(ax, x, y, text, **kw):
    kw = {"ha": "center", "va": "bottom", "fontsize": 9.5, "color": INK} | kw
    ax.text(x, y, text, **kw)


def which_business():
    v, one, price = an.scenario_values(), an.one_business_fails(), load_inputs()["price"]
    rows = [("Base case", v["base"], SOFT), ("Only Consumer goes wrong", one["Consumer"], BLUE),
            ("Only QuickBooks goes wrong", one["QuickBooks"], ORANGE), ("Bear case", v["bear"], SOFT)]
    fig, ax = plt.subplots(figsize=(6.6, 2.7))
    for i, (n, val, c) in enumerate(rows[::-1]):
        ax.barh(i, val, height=0.42, color=c)
        label(ax, val - 6, i, f"${val:,.0f}", ha="right", va="center", color="white" if c == BLUE else INK, fontweight="bold")
    ax.axvline(price, color=MUTED, lw=1.5, ls=(0, (4, 3)))
    label(ax, price + 5, 3.42, f"Price ${price:,.0f}", ha="left", va="bottom", color=MUTED)
    ax.set_yticks(range(4), [r[0] for r in rows[::-1]], color=INK)
    ax.xaxis.set_major_formatter(usd); ax.grid(axis="y", visible=False); ax.set_xlim(0, 450); ax.set_ylim(-0.5, 3.8)
    save(fig, "which_business")


def growth_split():
    tt, qb = an.turbotax_split()["all_units"], an.quickbooks_split()
    fig, axes = plt.subplots(1, 2, figsize=(9, 3.5), sharey=True, gridspec_kw={"width_ratios": [3, 2.1], "wspace": 0.08})
    for ax, d, title in ((axes[0], tt, "TurboTax"), (axes[1], qb, "QuickBooks Online")):
        for i, (y, r) in enumerate(d.iterrows()):
            for dx, k, c in ((-0.17, "volume", ORANGE), (0.17, "rate", BLUE)):
                ax.bar(i + dx, r[k], width=0.3, color=c)
                label(ax, i + dx, r[k] + (0.004 if r[k] >= 0 else -0.004), f"{r[k]:.1%}", va="bottom" if r[k] >= 0 else "top")
        ax.axhline(0, color=SOFT, lw=1); ax.set_xticks(range(len(d)), [f"FY{y}" for y in d.index])
        ax.set_title(title); ax.grid(axis="x", visible=False); ax.yaxis.set_major_formatter(pct)
    axes[0].set_ylim(-0.05, 0.215)
    h = [plt.Rectangle((0, 0), 1, 1, color=ORANGE), plt.Rectangle((0, 0), 1, 1, color=BLUE)]
    fig.legend(h, ["Units or customers", "Revenue per unit or customer"], loc="upper left", ncol=2, bbox_to_anchor=(0.09, 1.06))
    save(fig, "growth_split")


def quickbooks_growth():
    g = an.quickbooks_growth()
    rows = [("Other customers: more revenue from each", g["rest_rate"], BLUE), ("Mid-market customers", g["mid_market"], ORANGE),
            ("Other customers: more of them", g["rest_customers"], SOFT)]
    fig, ax = plt.subplots(figsize=(6.6, 2.1))
    for i, (n, val, c) in enumerate(rows[::-1]):
        ax.barh(i, val / 1000, height=0.45, color=c)
        label(ax, val / 1000 + 0.015, i, f"${val / 1000:.1f} billion", ha="left", va="center")
    ax.set_yticks(range(3), [r[0] for r in rows[::-1]], color=INK)
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"${v:.1f}")); ax.grid(axis="y", visible=False); ax.set_xlim(0, 1.25)
    save(fig, "quickbooks_growth")


def tax_volume():
    irs = pd.read_csv(an.DATA / "irs_efile.csv").set_index("season").self_prepared_efiled
    tt = an.metric("TurboTax US units").loc[2022:]
    fig, ax = plt.subplots(figsize=(8, 3.3))
    for s, c, n in ((irs / irs.iloc[0] * 100, BLUE, "All self prepared e-filed returns (IRS)"), (tt / tt.iloc[0] * 100, ORANGE, "TurboTax US units")):
        ax.plot(s.index, s, color=c, lw=2, marker="o", ms=6, mec="white", mew=1.5)
        label(ax, 2026.08, s.iloc[-1], f"{n}\n{s.iloc[-1]:.0f}", ha="left", va="center")
    ax.set_xticks(range(2022, 2027), [str(y) for y in range(2022, 2027)]); ax.set_xlim(2021.9, 2027.75); ax.set_ylim(86, 106); ax.set_yticks([90, 95, 100, 105])
    ax.set_ylabel("2022 = 100"); ax.grid(axis="x", visible=False)
    save(fig, "tax_volume")


def shared_costs():
    d = an.shared_costs().dropna(subset=["shared_growth"])
    fig, ax = plt.subplots(figsize=(8, 3.2))
    for k, c, n in (("revenue_growth", BLUE, "Revenue"), ("shared_growth", ORANGE, "Shared costs")):
        ax.plot(d.quarter, d[k], color=c, lw=2, marker="o", ms=6, mec="white", mew=1.5)
        label(ax, 4.1, d[k].iloc[-1], f"{n} {d[k].iloc[-1]:.0%}", ha="left", va="center")
    ax.set_xlim(-0.2, 5.0); ax.set_ylim(0, 0.2); ax.set_yticks([0, 0.05, 0.10, 0.15, 0.20]); ax.yaxis.set_major_formatter(pct); ax.grid(axis="x", visible=False)
    ax.set_ylabel("Growth on the year")
    save(fig, "shared_costs")


def guidance():
    g = an.guidance_record(); g = g[g.comparable == "yes"].reset_index(drop=True)
    fig, ax = plt.subplots(figsize=(8, 3.3))
    for i, r in g.iterrows():
        for dx, k, c in ((-0.18, "revenue_vs_mid", ORANGE), (0.18, "profit_vs_mid", BLUE)):
            ax.bar(i + dx, r[k], width=0.32, color=c)
            label(ax, i + dx, r[k] + (0.001 if r[k] >= 0 else -0.001), f"{r[k]:.1%}", va="bottom" if r[k] >= 0 else "top", fontsize=9)
    ax.axhline(0, color=SOFT, lw=1); ax.set_xticks(range(len(g)), [f"FY{y}" for y in g.fiscal_year])
    ax.yaxis.set_major_formatter(pct); ax.grid(axis="x", visible=False); ax.set_ylim(-0.022, 0.06)
    h = [plt.Rectangle((0, 0), 1, 1, color=ORANGE), plt.Rectangle((0, 0), 1, 1, color=BLUE)]
    fig.legend(h, ["Revenue", "Operating profit"], loc="upper left", ncol=2, bbox_to_anchor=(0.09, 1.0))
    ax.set_ylabel("Result against guidance midpoint")
    save(fig, "guidance")


def margins():
    inc = pd.read_csv(an.DATA / "income_statement.csv").set_index("line").T.astype(float)
    hist = inc["Adjusted operating income including stock compensation"] / inc["Total revenue"]
    hist.index = [int(i[2:]) for i in hist.index]
    fig, ax = plt.subplots(figsize=(8, 3.4))
    ax.plot(hist.index, hist, color=MUTED, lw=2, marker="o", ms=6, mec="white", mew=1.5)
    label(ax, 2023.1, hist.iloc[0] - 0.012, "Reported", ha="left", va="top", color=MUTED)
    for s, c in (("bull", AQUA), ("base", BLUE), ("bear", ORANGE)):
        m = run(s).lines["ebita_margin"][:5]
        ax.plot([2026] + YEARS[:5], [hist.iloc[-1]] + m, color=c, lw=2, marker="o", ms=5, mec="white", mew=1.2, zorder=3 if s == "base" else 2)
        label(ax, 2031.12, m[-1], f"{s.capitalize()} {m[-1]:.0%}", ha="left", va="center")
    ax.set_xticks(range(2023, 2032), [f"FY{y}" for y in range(2023, 2032)]); ax.set_xlim(2022.8, 2032.1); ax.set_ylim(0.18, 0.46)
    ax.yaxis.set_major_formatter(pct); ax.grid(axis="x", visible=False)
    save(fig, "margins")


def implied_growth():
    t = an.implied_growth_table(waccs=(None,)).iloc[0]
    rows = [
        ("FY2026 revenue growth, reported", 21448 / 18831 - 1, SOFT),
        ("FY2027 guidance, midpoint", (23081 + 23365) / 2 / 21448 - 1, SOFT),
        ("Base case average, FY2028 to FY2031", (run("base").lines["revenue_ex_mc"][4] / run("base").lines["revenue_ex_mc"][0]) ** 0.25 - 1, SOFT),
        ("Price implies: FY2028 to FY2036, then no growth", t[0.0], BLUE),
        ("Price implies: FY2028 to FY2036, then 3% a year", t[0.03], BLUE),
    ]
    fig, ax = plt.subplots(figsize=(5.6, 2.8))
    for i, (n, v, c) in enumerate(rows[::-1]):
        ax.barh(i, v, height=0.45, color=c)
        label(ax, max(v, 0) + 0.002, i, f"{v:.1%}", ha="left", va="center")
    ax.set_yticks(range(5), [r[0] for r in rows[::-1]], color=INK); ax.axvline(0, color=SOFT, lw=1)
    ax.xaxis.set_major_formatter(pct); ax.grid(axis="y", visible=False); ax.set_xlim(-0.01, 0.16)
    save(fig, "implied_growth")


def tornado():
    d = an.tornado().iloc[::-1].reset_index(drop=True); base = an.scenario_values()["base"]
    fig, ax = plt.subplots(figsize=(5.6, 3.9))
    for i, r in d.iterrows():
        ax.barh(i, r.low - base, left=base, height=0.5, color=ORANGE); ax.barh(i, r.high - base, left=base, height=0.5, color=BLUE)
        label(ax, r.low - 3, i, f"${r.low:,.0f}", ha="right", va="center", fontsize=9); label(ax, r.high + 3, i, f"${r.high:,.0f}", ha="left", va="center", fontsize=9)
    ax.axvline(base, color="white", lw=1.5); ax.set_yticks(range(len(d)), d.driver, color=INK)
    label(ax, base, len(d) - 0.42, f"Base ${base:,.0f}", color=MUTED)
    ax.xaxis.set_major_formatter(usd); ax.grid(axis="y", visible=False); ax.set_xlim(318, 495); ax.set_ylim(-0.6, len(d) + 0.2)
    h = [plt.Rectangle((0, 0), 1, 1, color=ORANGE), plt.Rectangle((0, 0), 1, 1, color=BLUE)]
    ax.legend(h, ["Worse for value", "Better for value"], loc="lower right", fontsize=8.5, bbox_to_anchor=(1.02, -0.02))
    save(fig, "tornado")


def cash_quality():
    d = an.cash_quality() / 1000
    a, b = d.iloc[:, 0], d.iloc[:, -1]
    fig, ax = plt.subplots(figsize=(8, 3.2))
    for i, y in enumerate(d.index):
        for dx, s, c in ((-0.18, a, SOFT), (0.18, b, BLUE)):
            ax.bar(i + dx, s[y], width=0.32, color=c); label(ax, i + dx, s[y] + 0.1, f"{s[y]:.1f}")
    ax.set_xticks(range(len(d)), d.index); ax.set_ylabel("$ billions"); ax.grid(axis="x", visible=False); ax.set_ylim(0, 10.4)
    h = [plt.Rectangle((0, 0), 1, 1, color=SOFT), plt.Rectangle((0, 0), 1, 1, color=BLUE)]
    ax.legend(h, ["Free cash flow as reported", "After stock pay, deferred tax and lending"], loc="upper left")
    save(fig, "cash_quality")


def risk_map():
    """Likelihood is a judgment. The dollar effect comes from the model."""
    d = an.risk_effects()
    levels = [v for v in ("Low", "Medium", "High") if v in set(d.likelihood)]
    column = {v: i for i, v in enumerate(levels)}
    short = {"R1": "Price increases resisted", "R2": "AI takes over bookkeeping", "R3": "TurboTax shrinks faster", "R4": "Costs return",
             "R5": "Higher interest rates", "R6": "Credit Karma slows", "R7": "Failed purchase", "R8": "Data breach", "R9": "Advertising penalty"}
    nudge = {"R1": 2.6, "R3": -1.6, "R5": -2.6}
    fig, ax = plt.subplots(figsize=(8, 4.2))
    for k, r in d.iterrows():
        x = column[r.likelihood] - 0.42
        ax.plot(x, r.effect, "o", ms=7, color=ORANGE if k in ("R1", "R2") else BLUE, mec="white", mew=1)
        amount = f"-${-r.effect:,.0f}" if r.effect <= -1 else "less than $1"
        label(ax, x + 0.03, r.effect + nudge.get(k, 0), f"{short[k]}, {amount}", ha="left", va="center", fontsize=9,
              bbox={"facecolor": "white", "edgecolor": "none", "pad": 1})
    for edge in [i + 0.5 for i in range(len(levels) - 1)]:
        ax.axvline(edge, color=GRID, lw=1)
    ax.set_xticks(range(len(levels)), levels, color=INK); ax.set_xlim(-0.5, len(levels) - 0.5); ax.set_ylim(-145, 8)
    ax.set_xlabel("How likely over two years (my judgment)"); ax.set_ylabel("Change in value per share")
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"-${-v:,.0f}" if v < 0 else "$0")); ax.grid(axis="x", visible=False)
    h = [plt.Line2D([], [], marker="o", ls="", ms=8, color=c) for c in (ORANGE, BLUE)]
    ax.legend(h, ["QuickBooks", "Everything else"], loc="lower right")
    save(fig, "risk_map")


ALL = [quickbooks_growth, which_business, growth_split, tax_volume, shared_costs, guidance, margins, implied_growth, tornado, cash_quality, risk_map]

if __name__ == "__main__":
    for f in ALL:
        f()
    print(f"drew {len(ALL)} figures in {FIG}")
