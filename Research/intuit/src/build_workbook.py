"""Write model/intuit_model.xlsx from the CSV files in data/.

Every calculation in the workbook is a live Excel formula. Two kinds of numbers
are typed in: sourced inputs, and the growth rates on the Reverse DCF sheet, which
analysis.py finds by search. The workbook then proves those rates by formula.
"""
from __future__ import annotations

import csv

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

from analysis import FY2026_MARGIN, PROBABILITY, WEIGHTS, implied_growth, one_business_fails, tornado
from model import EXPLICIT, ROOT, SCENARIOS, YEARS, cost_of_capital, load_inputs

DATA = ROOT / "data"
OUT = ROOT / "model" / "intuit_model.xlsx"

BLUE, BLACK, GREEN = "0000FF", "000000", "008000"
YELLOW = PatternFill("solid", fgColor="FFFF00")
HEAD = PatternFill("solid", fgColor="1A1A1A")
BAND = PatternFill("solid", fgColor="EEEEEE")
TOP = Border(top=Side(style="thin", color="808080"))
USD, PCT, MULT = '#,##0;(#,##0);"-"', '0.0%;(0.0%);"-"', '0.0"x"'
PX, DEC, DAY = '$#,##0.00', '#,##0.00;(#,##0.00);"-"', "0.000"

wb = Workbook()


def rows(name: str) -> list[dict[str, str]]:
    with open(DATA / name, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def num(v: str):
    return float(v) if v not in ("", None) else None


SOURCE = {r["id"]: r for r in rows("sources.csv")}


def cite(source_id: str) -> str:
    s = SOURCE[source_id]
    return f"{s['title']}, {s['publisher']}. {s['url']}".strip()


def sheet(title: str, heading: str, note: str, widths: dict[str, float]):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    ws["A1"] = heading
    ws["A1"].font = Font(name="Arial", size=14, bold=True)
    ws["A2"] = note
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="595959")
    for c, w in widths.items():
        ws.column_dimensions[c].width = w
    return ws


def put(ws, ref: str, v, fmt: str | None = None, kind: str | None = None, bold=False, key=False, wrap=False):
    c = ws[ref]
    c.value = v
    if kind is None:
        if isinstance(v, str) and v.startswith("="):
            kind = GREEN if "!" in v else BLACK
        elif isinstance(v, (int, float)):
            kind = BLUE
        else:
            kind = BLACK
    c.font = Font(name="Arial", size=10, color=kind, bold=bold)
    if fmt:
        c.number_format = fmt
    if key:
        c.fill = YELLOW
    note = isinstance(v, str) and not v.startswith("=") and not ref.startswith("A")
    c.alignment = Alignment(wrap_text=wrap, vertical="top", indent=1 if note else 0)
    return c


def header(ws, row: int, labels: list, start: int = 1):
    for i, h in enumerate(labels):
        c = ws.cell(row=row, column=start + i, value=h)
        c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="left" if start + i == 1 else "center", wrap_text=True, vertical="center")


def section(ws, row: int, text: str, width: int):
    for i in range(1, width + 1):
        ws.cell(row=row, column=i).fill = BAND
    put(ws, f"A{row}", text, bold=True)


# ------------------------------------------------------------------ Inputs
ws = sheet("Inputs", "Valuation inputs", "Blue is typed in, black is calculated, green comes from another sheet, yellow is a key judgment. $ millions unless stated.",
           {"A": 44, "B": 14, "C": 20, "D": 70, "E": 90})
header(ws, 4, ["Input", "Value", "Unit", "Basis", "Source"])
I: dict[str, str] = {}
r = 5
LABEL = {
    "price": "Share price", "risk_free": "Risk free rate", "observed_beta": "Intuit's own beta",
    "sector_unlevered_beta": "Software sector beta before debt", "tax_rate_fy27": "Tax rate in FY2027",
    "depreciation_pct": "Depreciation", "capex_pct": "Capital expenditure", "acquisitions_pct": "Small acquisitions",
    "loans_fy26": "Loans to customers, July 31, 2026", "loans_q1": "Loans to customers, October 31, 2026",
    "q1_ebita": "Adjusted operating income, Q1 FY2027", "q1_revenue": "Revenue, Q1 FY2027",
    "stub_midpoint_years": "Time to the middle of the rest of FY2027", "fy28_midpoint_years": "Time to the middle of FY2028",
    "customers_fy25": "QuickBooks Online paid customers, FY2025", "customers_fy26": "QuickBooks Online paid customers, FY2026",
    "online_fy26": "Online Ecosystem revenue, FY2026", "desktop_fy26": "Desktop Ecosystem revenue, FY2026",
    "tt_units_fy26": "TurboTax US units, FY2026", "turbotax_fy26": "TurboTax revenue, FY2026",
    "credit_karma_fy26": "Credit Karma revenue, FY2026", "protax_fy26": "ProTax revenue, FY2026",
    "mailchimp_fy26": "Mailchimp revenue, FY2026", "shared_cost_fy26": "Shared costs, FY2026",
}
judgment = {"tax_rate", "acquisitions_pct", "stub_midpoint_years"}
for d in rows("valuation_inputs.csv"):
    n, v = d["name"], float(d["value"])
    fmt = PCT if "fraction" in d["unit"] else (DEC if v < 100 and v != int(v) or d["unit"] in ("ratio", "years") else USD)
    if n == "price":
        fmt = PX
    if n in ("risk_free", "equity_risk_premium", "depreciation_pct", "capex_pct"):
        fmt = "0.00%"
    put(ws, f"A{r}", LABEL.get(n, n.replace("_", " ").capitalize()))
    put(ws, f"B{r}", v, fmt, key=n in judgment)
    put(ws, f"C{r}", d["unit"])
    put(ws, f"D{r}", d["basis"], wrap=True)
    put(ws, f"E{r}", cite(d["source_id"]), wrap=True)
    I[n] = f"Inputs!$B${r}"
    r += 1
L = {k: v.split("!")[1] for k, v in I.items()}
r += 1
section(ws, r, "Discount rate", 5)
wacc_rows = [
    ("market_cap", "Market value of shares", f"={L['price']}*{L['diluted_shares']}", USD, ""),
    ("sector_beta", "Sector beta with Intuit's debt", "={ub}*(1+(1-{t})*{d}/{mc})", DEC, "Average software risk, adjusted for Intuit's borrowing"),
    ("beta", "Beta used", "=({ob}+{sector_beta})/2", DEC, "Average of Intuit's own beta and the sector beta. Its own beta is probably too low, because the 2026 fall was company news, not market moves"),
    ("cost_equity", "Cost of equity", "={rf}+{beta}*{erp}", "0.00%", "Risk free rate plus beta times the equity risk premium"),
    ("cost_debt", "Cost of debt after tax", "={kd}*(1-{t})", "0.00%", ""),
    ("weight_equity", "Equity share of capital", "={mc}/({mc}+{d})", PCT, "Market value of shares, face value of debt"),
    ("wacc", "Discount rate (WACC)", "={weight_equity}*{cost_equity}+(1-{weight_equity})*{cost_debt}", "0.00%", "Weighted average cost of capital"),
]
m = dict(ub=L["sector_unlevered_beta"], t=L["tax_rate"], d=L["debt"], ob=L["observed_beta"], rf=L["risk_free"],
         erp=L["equity_risk_premium"], kd=L["pre_tax_cost_of_debt"])
for key, label, f, fmt, note in wacc_rows:
    r += 1
    put(ws, f"A{r}", label, bold=key == "wacc")
    put(ws, f"B{r}", f.format(**m), fmt, bold=key == "wacc")
    put(ws, f"D{r}", note, wrap=True)
    m[key if key != "market_cap" else "mc"] = f"$B${r}"
    I[key] = f"Inputs!$B${r}"
ws.freeze_panes = "B5"

# ------------------------------------------------------------- Assumptions
ws = sheet("Assumptions", "Scenario assumptions", "Change the blue cells. One block for each scenario. FY2032 to FY2036 fade in a straight line to the long run growth rate.",
           {"A": 44, "B": 11, "C": 11, "D": 11, "E": 11, "F": 11, "G": 12, "H": 100})
A: dict[tuple[str, str], int] = {}
NICE = {
    "online_arpc_growth": "QuickBooks Online revenue per customer growth",
    "online_customers_growth": "QuickBooks Online customer growth",
    "desktop_growth": "QuickBooks Desktop growth",
    "turbotax_units_growth": "TurboTax units growth",
    "turbotax_rev_per_unit_growth": "TurboTax revenue per unit growth",
    "credit_karma_growth": "Credit Karma growth",
    "protax_growth": "ProTax growth",
    "gbs_direct_margin": "QuickBooks segment direct margin",
    "consumer_direct_margin": "Consumer segment direct margin",
    "shared_cost_fixed_growth": "Shared cost growth, fixed part",
    "shared_cost_variable": "Shared cost growth per point of revenue growth",
    "shared_cost_growth_fy27": "Shared cost growth in FY2027",
    "mailchimp_revenue_growth": "Mailchimp growth in FY2027",
    "mailchimp_direct_margin": "Mailchimp direct margin in FY2027",
    "mailchimp_shared_cost_leaving": "Mailchimp shared cost that leaves with the sale",
    "terminal_growth": "Long run growth after FY2036",
}
r = 4
for s in SCENARIOS:
    header(ws, r, [f"{s.capitalize()} case"] + [f"FY{y}E" for y in EXPLICIT] + ["Unit", "Basis"])
    for d in [x for x in rows("assumptions.csv") if x["scenario"] == s]:
        r += 1
        put(ws, f"A{r}", NICE[d["driver"]])
        for i, y in enumerate(EXPLICIT):
            v = num(d[f"FY{y % 100}"])
            if v is not None:
                put(ws, f"{col(2 + i)}{r}", v, DEC if d["driver"] == "shared_cost_variable" else PCT, key=True)
        put(ws, f"G{r}", d["unit"])
        put(ws, f"H{r}", d["basis"], wrap=True)
        A[(s, d["driver"])] = r
    r += 2
ws.freeze_panes = "B4"

# ----------------------------------------------------------- Scenario engines
E: dict[str, int] = {}


def engine(s: str):
    title = s.capitalize()
    ws = sheet(title, f"{title} case: forecast and discounted cash flow",
               "$ millions unless stated. Fiscal years end July 31. FY2027 to FY2031 use the Assumptions sheet; FY2032 to FY2036 fade to long run growth.",
               {"A": 46, "B": 13, **{col(i): 11 for i in range(3, 13)}})
    header(ws, 4, ["", "FY2026A"] + [f"FY{y}E" for y in YEARS])
    c0, cs = "B", [col(3 + i) for i in range(10)]
    ex, fade = cs[:5], cs[5:]
    line = {"r": 4}

    def row(key: str, label: str, fmt: str, first=None, body=None, faded=None, bold=False):
        line["r"] += 1
        R = line["r"]
        E[key] = R
        put(ws, f"A{R}", label, bold=bold)
        if first is not None:
            put(ws, f"{c0}{R}", first, fmt, bold=bold)
        for i, c in enumerate(cs):
            f = body if (c in ex or faded is None) else faded
            if f is None:
                continue
            p = c0 if i == 0 else cs[i - 1]
            v = f(c, p, i)
            if v is not None:
                put(ws, f"{c}{R}", v, fmt, bold=bold)
        if bold:
            for i in range(1, 13):
                ws.cell(row=R, column=i).border = TOP

    def sec(text):
        line["r"] += 1
        section(ws, line["r"], text, 12)

    def a(driver, c):  # assumption cell for the same year
        return f"Assumptions!{col(2 + cs.index(c))}${A[(s, driver)]}"

    def one(driver):
        return f"Assumptions!$B${A[(s, driver)]}"

    e = lambda k, c: f"{c}{E[k]}"
    dash = lambda c, p, i: None

    row("k", "Fade weight", PCT, None, lambda c, p, i: 0 if False else None, lambda c, p, i: (i - 4) / 5)
    for c in fade:
        ws[f"{c}{E['k']}"].font = Font(name="Arial", size=10, color=BLACK)
    sec("Revenue: QuickBooks segment")
    row("cust", "Online paid customers, year end (m)", DEC, f"={I['customers_fy26']}",
        lambda c, p, i: f"={e('cust', p)}*(1+{a('online_customers_growth', c)})", dash)
    row("avg", "Online paid customers, average (m)", DEC, f"=({I['customers_fy25']}+{I['customers_fy26']})/2",
        lambda c, p, i: f"=({e('cust', p)}+{e('cust', c)})/2", dash)
    line["r"] += 0
    # revenue per customer needs online revenue, which sits two rows below
    E["online"] = line["r"] + 2
    row("arpc", "Revenue per average customer ($)", USD, f"=B{E['online']}/B{E['avg']}",
        lambda c, p, i: f"={e('arpc', p)}*(1+{a('online_arpc_growth', c)})", dash)
    row("online", "Online Ecosystem revenue", USD, f"={I['online_fy26']}",
        lambda c, p, i: f"={e('avg', c)}*{e('arpc', c)}", dash)
    row("desktop", "Desktop Ecosystem revenue", USD, f"={I['desktop_fy26']}",
        lambda c, p, i: f"={e('desktop', p)}*(1+{a('desktop_growth', c)})", dash)
    E["gbs_g"] = line["r"] + 2
    row("gbs", "QuickBooks segment revenue", USD, f"={e('online', 'B')}+{e('desktop', 'B')}",
        lambda c, p, i: f"={e('online', c)}+{e('desktop', c)}",
        lambda c, p, i: f"={e('gbs', p)}*(1+{e('gbs_g', c)})", bold=True)
    g31 = lambda k: f"${ex[-1]}{E[k]}"
    row("gbs_g", "  growth", PCT, None, lambda c, p, i: f"={e('gbs', c)}/{e('gbs', p)}-1",
        lambda c, p, i: f"={g31('gbs_g')}+({one('terminal_growth')}-{g31('gbs_g')})*{e('k', c)}")
    sec("Revenue: Consumer segment")
    row("units", "TurboTax US units (m)", DEC, f"={I['tt_units_fy26']}",
        lambda c, p, i: f"={e('units', p)}*(1+{a('turbotax_units_growth', c)})", dash)
    E["tt"] = line["r"] + 2
    row("per", "TurboTax revenue per unit ($)", DEC, f"=B{E['tt']}/B{E['units']}",
        lambda c, p, i: f"={e('per', p)}*(1+{a('turbotax_rev_per_unit_growth', c)})", dash)
    row("tt", "TurboTax revenue", USD, f"={I['turbotax_fy26']}", lambda c, p, i: f"={e('units', c)}*{e('per', c)}", dash)
    row("ck", "Credit Karma revenue", USD, f"={I['credit_karma_fy26']}",
        lambda c, p, i: f"={e('ck', p)}*(1+{a('credit_karma_growth', c)})", dash)
    row("pro", "ProTax revenue", USD, f"={I['protax_fy26']}",
        lambda c, p, i: f"={e('pro', p)}*(1+{a('protax_growth', c)})", dash)
    E["con_g"] = line["r"] + 2
    row("con", "Consumer segment revenue", USD, f"=SUM(B{E['tt']}:B{E['pro']})",
        lambda c, p, i: f"=SUM({c}{E['tt']}:{c}{E['pro']})",
        lambda c, p, i: f"={e('con', p)}*(1+{e('con_g', c)})", bold=True)
    row("con_g", "  growth", PCT, None, lambda c, p, i: f"={e('con', c)}/{e('con', p)}-1",
        lambda c, p, i: f"={g31('con_g')}+({one('terminal_growth')}-{g31('con_g')})*{e('k', c)}")
    sec("Revenue: total")
    row("mc", "Mailchimp revenue (sold at the end of FY2027)", USD, f"={I['mailchimp_fy26']}",
        lambda c, p, i: f"={e('mc', p)}*(1+{one('mailchimp_revenue_growth')})" if i == 0 else 0)
    row("ex", "Revenue without Mailchimp", USD, f"=B{E['gbs']}+B{E['con']}", lambda c, p, i: f"={e('gbs', c)}+{e('con', c)}")
    row("ex_g", "  growth", PCT, None, lambda c, p, i: f"={e('ex', c)}/{e('ex', p)}-1")
    row("rev", "Total revenue", USD, f"=B{E['ex']}+B{E['mc']}", lambda c, p, i: f"={e('ex', c)}+{e('mc', c)}", bold=True)
    row("rev_g", "  growth", PCT, None, lambda c, p, i: f"={e('rev', c)}/{e('rev', p)}-1")
    sec("Profit")
    last = lambda c: c if c in ex else ex[-1]
    row("gp", "QuickBooks segment direct profit", USD, 8928, lambda c, p, i: f"={e('gbs', c)}*{a('gbs_direct_margin', last(c))}")
    row("cp", "Consumer segment direct profit", USD, 6308, lambda c, p, i: f"={e('con', c)}*{a('consumer_direct_margin', last(c))}")
    row("mp", "Mailchimp direct profit", USD, 604, lambda c, p, i: f"={e('mc', c)}*{one('mailchimp_direct_margin')}")
    E["sh"] = line["r"] + 2
    row("leave", "Shared cost that leaves with Mailchimp", USD, None,
        lambda c, p, i: f"=-{e('sh', p)}*{e('mc', p)}/{e('rev', p)}*{one('mailchimp_shared_cost_leaving')}" if i == 1 else 0)

    def shared(c, p, i):
        if i == 0:
            return f"={e('sh', p)}*(1+{one('shared_cost_growth_fy27')})"
        formula = f"{a('shared_cost_fixed_growth', last(c))}+{a('shared_cost_variable', last(c))}*{e('ex_g', c)}"
        base = f"({e('sh', p)}+{e('leave', c)})"
        if c in ex:
            return f"={base}*(1+{formula})"
        return f"={base}*(1+(1-{e('k', c)})*({formula})+{e('k', c)}*{e('ex_g', c)})"

    row("sh", "Shared costs, including stock compensation", USD, f"={I['shared_cost_fy26']}", shared)
    row("ebita", "Adjusted operating income after stock compensation", USD, f"=B{E['gp']}+B{E['cp']}+B{E['mp']}-B{E['sh']}",
        lambda c, p, i: f"={e('gp', c)}+{e('cp', c)}+{e('mp', c)}-{e('sh', c)}", bold=True)
    row("mar", "  margin", PCT, f"=B{E['ebita']}/B{E['rev']}", lambda c, p, i: f"={e('ebita', c)}/{e('rev', c)}")
    sec("Free cash flow")
    row("tax", "Tax", USD, None, lambda c, p, i: f"=-{e('ebita', c)}*{I['tax_rate_fy27'] if i == 0 else I['tax_rate']}")
    row("dep", "Depreciation added back", USD, None, lambda c, p, i: f"={e('rev', c)}*{I['depreciation_pct']}")
    row("capex", "Capital expenditure", USD, None, lambda c, p, i: f"=-{e('rev', c)}*{I['capex_pct']}")
    row("acq", "Small acquisitions", USD, None, lambda c, p, i: f"=-{e('rev', c)}*{I['acquisitions_pct']}")
    row("loans", "Loans to customers, year end", USD, f"={I['loans_fy26']}", lambda c, p, i: f"=$B{E['loans'] if 'loans' in E else 0}*{e('gbs', c)}/$B{E['gbs']}")
    row("dl", "Cash used to grow loans", USD, None, lambda c, p, i: f"={e('loans', p)}-{e('loans', c)}")
    row("fcf", "Free cash flow, full year", USD, None,
        lambda c, p, i: f"={e('ebita', c)}+SUM({c}{E['tax']}:{c}{E['acq']})+{e('dl', c)}", bold=True)
    row("adj", "Less first quarter of FY2027, already in the October balance sheet", USD, None,
        lambda c, p, i: (f"=-{I['q1_ebita']}*(1-{I['tax_rate_fy27']})-({e('dep', c)}+{e('capex', c)}+{e('acq', c)})*{I['q1_revenue']}/{e('rev', c)}"
                         f"+({I['loans_q1']}-{e('loans', p)})") if i == 0 else 0)
    row("flow", "Cash flow to discount", USD, None, lambda c, p, i: f"={e('fcf', c)}+{e('adj', c)}")
    row("t", "Years from December 24, 2026", DEC, None,
        lambda c, p, i: f"={I['stub_midpoint_years']}" if i == 0 else (f"={I['fy28_midpoint_years']}" if i == 1 else f"={e('t', p)}+1"))
    row("pv", "Present value", USD, None, lambda c, p, i: f"={e('flow', c)}/(1+{I['wacc']})^{e('t', c)}")
    sec("Value")
    z = cs[-1]
    tg = one("terminal_growth")
    net = f"({I['depreciation_pct']}-{I['capex_pct']}-{I['acquisitions_pct']})"
    items = [
        ("v_sum", "Present value of FY2027 to FY2036 cash flow", f"=SUM(C{E['pv']}:{z}{E['pv']})", USD),
        ("v_f37", "FY2037 cash flow", f"={z}{E['ebita']}*(1+{tg})*(1-{I['tax_rate']})+{z}{E['rev']}*(1+{tg})*{net}-{z}{E['loans']}*{tg}", USD),
        ("v_tv", "Present value of all later years", f"=B{{v_f37}}/({I['wacc']}-{tg})/(1+{I['wacc']})^{z}{E['t']}", USD),
        ("v_ev", "Value of the business", "=B{v_sum}+B{v_tv}", USD),
        ("v_cash", "Plus cash and investments", f"={I['cash_and_investments']}", USD),
        ("v_debt", "Less debt", f"=-{I['debt']}", USD),
        ("v_mc", "Plus Mailchimp sale price", f"={I['mailchimp_proceeds']}", USD),
        ("v_eq", "Value of the shares", "=SUM(B{v_ev}:B{v_mc})", USD),
        ("v_ps", "Value per share", f"=B{{v_eq}}/{I['diluted_shares']}", PX),
        ("v_up", "Compared with the share price", f"=B{{v_ps}}/{I['price']}-1", PCT),
        ("v_share", "Share of business value from after FY2036", "=B{v_tv}/B{v_ev}", PCT),
    ]
    for k, label, f, fmt in items:
        line["r"] += 1
        E[k] = line["r"]
        put(ws, f"A{E[k]}", label, bold=k == "v_ps")
        put(ws, f"B{E[k]}", f.format(**{q: E[q] for q in E if q.startswith("v_")}), fmt, bold=k == "v_ps")
    ws.freeze_panes = "C5"


for s in SCENARIOS:
    engine(s)

# ----------------------------------------------------------------- Statements
inc = {d["line"]: d for d in rows("income_statement.csv")}
bal = {d["line"]: d for d in rows("balance_sheet.csv")}
csh = {d["line"]: d for d in rows("cash_flow.csv")}
sta = {d["name"]: d for d in rows("statement_assumptions.csv")}
HY = ["FY2023", "FY2024", "FY2025", "FY2026"]
H = ["B", "C", "D", "E"]
F = ["F", "G", "H", "I", "J"]
ENG = dict(zip(F, ["C", "D", "E", "F", "G"]))
W = {"A": 52, **{c: 11.5 for c in H + F}, "K": 70}

ws = sheet("Statement inputs", "Assumptions used only by the three statements",
           "These affect earnings per share, the balance sheet and buybacks. They do not affect the value per share.",
           {"A": 34, **{c: 11 for c in "BCDEF"}, "G": 22, "H": 100})
header(ws, 4, ["Input"] + [f"FY{y}E" for y in EXPLICIT] + ["Unit", "Basis"])
SI = {}
for i, (n, d) in enumerate(sta.items()):
    r = 5 + i
    SI[n] = r
    put(ws, f"A{r}", n.replace("_", " ").capitalize())
    for j, y in enumerate(EXPLICIT):
        v = num(d[f"FY{y % 100}"])
        if v is not None:
            put(ws, f"{col(2 + j)}{r}", v, PCT if "fraction" in d["unit"] else (DEC if d["unit"] == "USD" else USD))
    put(ws, f"G{r}", d["unit"])
    put(ws, f"H{r}", d["basis"], wrap=True)
si = lambda n, c: f"'Statement inputs'!{col(2 + F.index(c))}${SI[n]}"
si1 = lambda n: f"'Statement inputs'!$B${SI[n]}"

SEL = "Summary!$B$5"
pick = lambda key, c: f"CHOOSE({SEL},Bear!{ENG[c]}{E[key]},Base!{ENG[c]}{E[key]},Bull!{ENG[c]}{E[key]})"
prev = lambda c: {"F": "E", "G": "F", "H": "G", "I": "H", "J": "I"}[c]

S: dict[str, dict[str, int]] = {"Income": {}, "Balance": {}, "Cash": {}}


def statement(name, heading, note, plan):
    ws = sheet(name, heading, note, W)
    header(ws, 4, ["$ millions"] + [y + "A" for y in HY] + [f"FY{y}E" for y in EXPLICIT] + ["How the forecast works"])
    for i, p in enumerate(plan):
        S[name][p[0]] = 5 + i
    for key, label, hist, fcst, fmt, bold, how in plan:
        R = S[name][key]
        if hist == "section":
            section(ws, R, label, 11)
            continue
        put(ws, f"A{R}", label, bold=bold)
        for c, y in zip(H, HY):
            v = hist(c, y) if callable(hist) else None
            if v is not None:
                put(ws, f"{c}{R}", v, fmt, bold=bold)
        for c in F:
            v = fcst(c, prev(c)) if fcst else None
            if v is not None:
                put(ws, f"{c}{R}", v, fmt, bold=bold)
        put(ws, f"K{R}", how, wrap=True)
        if bold:
            for i in range(1, 11):
                ws.cell(row=R, column=i).border = TOP
    ws.freeze_panes = "B5"
    return ws


inc_v = lambda n: (lambda c, y: num(inc[n][y]))
bal_v = lambda *n: (lambda c, y: "=" + "+".join(str(int(num(bal[k][y]))) for k in n) if len(n) > 1 else num(bal[n[0]][y]))
csh_v = lambda n: (lambda c, y: num(csh[n][y]))
i_ = lambda k, c: f"{c}{S['Income'][k]}"
b_ = lambda k, c: f"{c}{S['Balance'][k]}"
c_ = lambda k, c: f"{c}{S['Cash'][k]}"
In = lambda k, c: "Income!" + i_(k, c)
Ba = lambda k, c: "Balance!" + b_(k, c)
Ca = lambda k, c: "Cash!" + c_(k, c)

income_plan = [
    ("rev", "Revenue", inc_v("Total revenue"), lambda c, p: f"={pick('rev', c)}", USD, True, "From the scenario chosen on the Summary sheet"),
    ("g", "  growth", lambda c, y: None if c == "B" else f"={i_('rev', c)}/{i_('rev', chr(ord(c) - 1))}-1", lambda c, p: f"={i_('rev', c)}/{i_('rev', p)}-1", PCT, False, "FY2028 falls because Mailchimp leaves"),
    ("ebita", "Adjusted operating income after stock compensation", inc_v("Adjusted operating income including stock compensation"), lambda c, p: f"={pick('ebita', c)}", USD, False, "From the scenario. Company measure for past years"),
    ("am", "Amortization of acquired intangibles", lambda c, y: f"=-({inc['Amortization of acquired technology'][y]}+{inc['Amortization of other acquired intangibles'][y]})", lambda c, p: f"=-{si('amortization', c)}", USD, False, "Statement inputs"),
    ("rs", "Restructuring and other adjustments", lambda c, y: f"={i_('op', c)}-{i_('ebita', c)}-{i_('am', c)}", lambda c, p: f"=-{si('restructuring_other', c)}", USD, False, "Past years are the balancing amount between the two reported profit measures"),
    ("op", "Operating income (GAAP)", inc_v("Operating income"), lambda c, p: f"=SUM({c}{{ebita}}:{c}{{rs}})", USD, True, ""),
    ("om", "  margin", lambda c, y: f"={i_('op', c)}/{i_('rev', c)}", lambda c, p: f"={i_('op', c)}/{i_('rev', c)}", PCT, False, ""),
    ("ie", "Interest expense", inc_v("Interest expense"), lambda c, p: f"=-{si('interest_rate_debt', c)}*AVERAGE({Ba('std', p)}+{Ba('ltd', p)},{Ba('std', c)}+{Ba('ltd', c)})", USD, False, "Rate times average debt"),
    ("ii", "Interest and other income", inc_v("Interest and other income"), lambda c, p: f"={si('interest_rate_cash', c)}*({Ba('cash', p)}+{Ba('inv', p)}+{Ba('lti', p)})", USD, False, "Rate times opening cash and investments, which avoids a circular formula"),
    ("pt", "Income before tax", lambda c, y: f"=SUM({i_('op', c)},{i_('ie', c)},{i_('ii', c)})", lambda c, p: f"=SUM({i_('op', c)},{i_('ie', c)},{i_('ii', c)})", USD, True, ""),
    ("tx", "Income tax", lambda c, y: -num(inc["Income tax"][y]), lambda c, p: f"=-{i_('pt', c)}*{I['tax_rate_fy27'] if c == 'F' else I['tax_rate']}", USD, False, ""),
    ("ni", "Net income", lambda c, y: f"={i_('pt', c)}+{i_('tx', c)}", lambda c, p: f"={i_('pt', c)}+{i_('tx', c)}", USD, True, ""),
    ("sh", "Diluted shares (m)", inc_v("Diluted shares"), lambda c, p: f"={si1('diluted_shares_fy27')}" if c == "F" else f"={p}{{sh}}-{Ca('bb', c).replace('Cash!', 'Cash!')}*-1/{c}{{px}}+{i_('sbc', c)}*(1-{si('stock_withheld_share', c)})/{c}{{px}}", USD, False, "Last year, less shares bought back, plus new shares for staff"),
    ("eps", "Diluted EPS ($)", lambda c, y: f"={i_('ni', c)}/{i_('sh', c)}", lambda c, p: f"={i_('ni', c)}/{i_('sh', c)}", DEC, True, "Reported figures: 8.42, 10.43, 13.67, 16.46. Rounded share counts explain small gaps"),
    ("px", "Assumed buyback price ($)", None, lambda c, p: f"={I['price']}" if c == "F" else (f"={I['price']}*(1+{I['cost_equity']})^{I['fy28_midpoint_years']}" if c == "G" else f"={p}{{px}}*(1+{I['cost_equity']})"), DEC, False, "Today's price growing at the cost of equity. If the shares are cheap, this is cautious"),
    ("sbc", "Stock compensation (already in operating income)", inc_v("Stock compensation (included above)"), lambda c, p: f"={si1('stock_compensation_fy27')}" if c == "F" else f"={si('stock_compensation_pct', c)}*{i_('rev', c)}", USD, False, "Goal of 8% of revenue by FY2030"),
]
balance_plan = [
    ("cash", "Cash and equivalents", bal_v("Cash and equivalents"), lambda c, p: f"={Ca('end', c)}", USD, False, "From the cash flow statement"),
    ("inv", "Investments", bal_v("Investments"), lambda c, p: f"={b_('inv', p)}", USD, False, "Held flat"),
    ("ar", "Accounts receivable", bal_v("Accounts receivable"), lambda c, p: f"={b_('ar', p)}*{In('rev', c)}/{In('rev', p)}", USD, False, "Grows with revenue"),
    ("loans", "Loans to customers held for investment", bal_v("Notes receivable held for investment"), lambda c, p: f"={pick('loans', c)}", USD, False, "Grows with the QuickBooks segment"),
    ("hfs", "Loans held for sale", bal_v("Notes receivable held for sale"), lambda c, p: f"={b_('hfs', p)}", USD, False, "Held flat"),
    ("pre", "Prepaid, taxes receivable and other", bal_v("Income taxes receivable", "Prepaid and other current assets"), lambda c, p: f"={b_('pre', p)}*{In('rev', c)}/{In('rev', p)}", USD, False, "Grows with revenue"),
    ("cf", "Customer funds held", bal_v("Funds receivable and held for customers"), lambda c, p: f"={b_('cf', p)}", USD, False, "Belongs to customers. Held flat, with an equal liability"),
    ("lti", "Long term investments", bal_v("Long term investments"), lambda c, p: f"={b_('lti', p)}" + ("+368" if c == "F" else ""), USD, False, "FY2027 adds the 368 of shares in the Mailchimp buyer"),
    ("ppe", "Property and equipment", bal_v("Property and equipment"), lambda c, p: f"={b_('ppe', p)}-{Ca('capex', c)}-{Ca('dep', c)}", USD, False, "Plus capital spending, less depreciation"),
    ("gw", "Goodwill", bal_v("Goodwill"), lambda c, p: f"={b_('gw', p)}-{Ca('acq', c)}" + (f"-{I['mailchimp_proceeds']}" if c == "F" else ""), USD, False, "Simplification: Mailchimp leaves the books at its sale price, so no gain or loss. Intuit expects a gain but gives no amount"),
    ("ia", "Acquired intangible assets", bal_v("Acquired intangible assets"), lambda c, p: f"={b_('ia', p)}+{In('am', c)}", USD, False, "Less amortization"),
    ("oa", "Leases, deferred tax and other assets", bal_v("Operating lease assets", "Long term deferred tax asset", "Other assets"), lambda c, p: f"={b_('oa', p)}", USD, False, "Held flat"),
    ("ta", "Total assets", lambda c, y: f"=SUM({b_('cash', c)}:{b_('oa', c)})", lambda c, p: f"=SUM({b_('cash', c)}:{b_('oa', c)})", USD, True, ""),
    ("std", "Short term debt", bal_v("Short term debt"), lambda c, p: f"={si('debt_short', c)}", USD, False, "Statement inputs"),
    ("ap", "Accounts payable", bal_v("Accounts payable"), lambda c, p: f"={b_('ap', p)}*{In('rev', c)}/{In('rev', p)}", USD, False, "Grows with revenue"),
    ("dr", "Deferred revenue", bal_v("Deferred revenue"), lambda c, p: f"={b_('dr', p)}*{In('rev', c)}/{In('rev', p)}", USD, False, "Grows with revenue"),
    ("ac", "Accrued pay, taxes and other", bal_v("Accrued compensation", "Income taxes payable", "Other current liabilities"), lambda c, p: f"={b_('ac', p)}+({b_('ar', c)}-{b_('ar', p)})+({b_('pre', c)}-{b_('pre', p)})-({b_('ap', c)}-{b_('ap', p)})-({b_('dr', c)}-{b_('dr', p)})", USD, False, "Set so working capital neither adds nor uses cash. It used 639 in total over FY2024 to FY2026"),
    ("cfl", "Customer funds owed", bal_v("Funds payable to customers"), lambda c, p: f"={b_('cfl', p)}", USD, False, "Equals the asset"),
    ("ltd", "Long term debt", bal_v("Long term debt"), lambda c, p: f"={si('debt_long', c)}", USD, False, "Statement inputs"),
    ("ol", "Leases, deferred tax and other liabilities", bal_v("Deferred tax liability", "Operating lease liabilities", "Other long term liabilities"), lambda c, p: f"={b_('ol', p)}", USD, False, "Held flat"),
    ("tl", "Total liabilities", lambda c, y: f"=SUM({b_('std', c)}:{b_('ol', c)})", lambda c, p: f"=SUM({b_('std', c)}:{b_('ol', c)})", USD, True, ""),
    ("eq", "Shareholders' equity", bal_v("Stockholders equity"), lambda c, p: f"={b_('eq', p)}+{In('ni', c)}+{In('sbc', c)}+{Ca('bb', c)}+{Ca('dv', c)}+{Ca('wt', c)}+{Ca('si', c)}", USD, False, "Plus profit and stock pay, less cash returned"),
    ("chk", "Balance check (should be zero)", lambda c, y: f"=ROUND({b_('ta', c)}-{b_('tl', c)}-{b_('eq', c)},3)", lambda c, p: f"=ROUND({b_('ta', c)}-{b_('tl', c)}-{b_('eq', c)},3)", USD, True, ""),
]
free = lambda c: f"({c_('cfo', c)}+{c_('inv', c)}+{c_('dv', c)}+{c_('wt', c)}+{c_('si', c)}+{c_('debt', c)})"
cash_plan = [
    ("ni", "Net income", lambda c, y: f"={In('ni', c)}", lambda c, p: f"={In('ni', c)}", USD, False, ""),
    ("dep", "Depreciation", csh_v("Depreciation"), lambda c, p: f"={pick('dep', c)}", USD, False, "From the scenario"),
    ("am", "Amortization of acquired intangibles", csh_v("Amortization of acquired intangibles"), lambda c, p: f"=-{In('am', c)}", USD, False, "FY2024 differs from the income statement by 1 in the filing"),
    ("sbc", "Stock compensation", csh_v("Stock compensation"), lambda c, p: f"={In('sbc', c)}", USD, False, "No cash leaves, so it is added back here. The valuation does not add it back"),
    ("dt", "Deferred income taxes", csh_v("Deferred income taxes"), lambda c, p: 0, USD, False, "Set to zero. The 1,279 benefit in FY2026 is not repeated"),
    ("ot", "Other adjustments", csh_v("Other adjustments"), lambda c, p: 0, USD, False, ""),
    ("wc", "Working capital", csh_v("Changes in operating assets and liabilities"), lambda c, p: f"=ROUND(-({Ba('ar', c)}-{Ba('ar', p)})-({Ba('pre', c)}-{Ba('pre', p)})+({Ba('ap', c)}-{Ba('ap', p)})+({Ba('dr', c)}-{Ba('dr', p)})+({Ba('ac', c)}-{Ba('ac', p)}),6)", USD, False, "Zero by design"),
    ("cfo", "Cash from operations", csh_v("Cash from operations"), lambda c, p: f"=SUM({c_('ni', c)}:{c_('wc', c)})", USD, True, "The FY2024 lines add to 4,882; the filing total is 4,884"),
    ("capex", "Capital expenditure", csh_v("Capital expenditure"), lambda c, p: f"={pick('capex', c)}", USD, False, "From the scenario"),
    ("acq", "Acquisitions", csh_v("Acquisitions"), lambda c, p: f"={pick('acq', c)}", USD, False, "Small deals only"),
    ("ln", "Loans made, net", csh_v("Loans made net of repayments and sales"), lambda c, p: f"={pick('dl', c)}", USD, False, "From the scenario"),
    ("oi", "Other investing, including the Mailchimp sale", csh_v("Other investing"), lambda c, p: f"={I['mailchimp_proceeds']}-368" if c == "F" else 0, USD, False, "Sale booked at the end of FY2027: 3,680 less 368 put into the buyer's shares"),
    ("inv", "Cash from investing", csh_v("Cash used in investing"), lambda c, p: f"=SUM({c_('capex', c)}:{c_('oi', c)})", USD, True, ""),
    ("bb", "Share buybacks", csh_v("Share buybacks"), lambda c, p: f"=-{si1('buyback_fy27')}" if c == "F" else f"=-MAX(0,{si('buyback_share_of_cash', c)}*{free(c)}" + (f"+{I['mailchimp_proceeds']}-368)" if c == "G" else ")"), USD, False, "Share of cash left over. FY2028 adds the Mailchimp proceeds. Management plans to spend them within fiscal 2027"),
    ("dv", "Dividends", csh_v("Dividends"), lambda c, p: f"=-{si('dividend_per_share', c)}*{In('sh', p)}", USD, False, "Uses last year's share count, which avoids a circular formula"),
    ("wt", "Taxes paid on vested stock", csh_v("Taxes paid on vested stock"), lambda c, p: f"=-{si('stock_withheld_share', c)}*{In('sbc', c)}", USD, False, ""),
    ("si", "Stock issued to employees", csh_v("Stock issued to employees"), lambda c, p: f"={si('stock_plan_cash', c)}", USD, False, ""),
    ("debt", "Debt issued less repaid", csh_v("Debt issued less repaid"), lambda c, p: f"={Ba('std', c)}+{Ba('ltd', c)}-{Ba('std', p)}-{Ba('ltd', p)}", USD, False, ""),
    ("cfd", "Customer funds and other", csh_v("Customer funds and other financing"), lambda c, p: 0, USD, False, "Customer money is left out of the forecast"),
    ("fin", "Cash from financing", csh_v("Cash used in financing"), lambda c, p: f"=SUM({c_('bb', c)}:{c_('cfd', c)})", USD, True, ""),
    ("net", "Net change", lambda c, y: f"={c_('cfo', c)}+{c_('inv', c)}+{c_('fin', c)}", lambda c, p: f"={c_('cfo', c)}+{c_('inv', c)}+{c_('fin', c)}", USD, True, "Past years include customer cash and leave out small currency effects"),
    ("end", "Cash and equivalents, year end", lambda c, y: f"={Ba('cash', c)}", lambda c, p: f"={c_('end', p)}+{c_('net', c)}", USD, True, "Intuit's own cash only"),
    ("s1", "Link to the valuation", "section", None, None, False, ""),
    ("u1", "Cash from operations and investing, without the Mailchimp sale", None, lambda c, p: f"={c_('cfo', c)}+{c_('capex', c)}+{c_('acq', c)}+{c_('ln', c)}", USD, False, ""),
    ("u2", "Less stock compensation", None, lambda c, p: f"=-{c_('sbc', c)}", USD, False, "Treated as a real cost in the valuation"),
    ("u3", "Remove interest after tax", None, lambda c, p: f"=-({In('ie', c)}+{In('ii', c)})*(1-{I['tax_rate_fy27'] if c == 'F' else I['tax_rate']})", USD, False, ""),
    ("u4", "Remove tax saved by amortization, and restructuring", None, lambda c, p: f"={In('am', c)}*{I['tax_rate_fy27'] if c == 'F' else I['tax_rate']}-{In('rs', c)}*(1-{I['tax_rate_fy27'] if c == 'F' else I['tax_rate']})", USD, False, "The valuation gives no credit for this tax saving, which is cautious"),
    ("u5", "Free cash flow used in the valuation", None, lambda c, p: f"=SUM({c_('u1', c)}:{c_('u4', c)})", USD, True, ""),
    ("u6", "Difference from the scenario sheet (should be zero)", None, lambda c, p: f"=ROUND({c_('u5', c)}-{pick('fcf', c)},3)", USD, True, ""),
]
for nm, pl in (("Income", income_plan), ("Balance", balance_plan), ("Cash", cash_plan)):
    for i, p in enumerate(pl):
        S[nm][p[0]] = 5 + i


def fix(plan, name):
    """Fill {key} placeholders with row numbers."""
    out = []
    for key, label, hist, fcst, fmt, bold, how in plan:
        if fcst:
            f0 = fcst
            def fcst(c, p, f0=f0):
                v = f0(c, p)
                return v.format(**S[name]) if isinstance(v, str) and "{" in v else v
        out.append((key, label, hist, fcst, fmt, bold, how))
    return out


statement("Income", "Income statement", "History is as reported. The forecast follows the scenario chosen on the Summary sheet.", fix(income_plan, "Income"))
statement("Balance", "Balance sheet, July 31", "Forecast balances link to the cash flow statement, and the check row must stay at zero.", balance_plan)
statement("Cash", "Cash flow statement", "The last block ties the statements to the cash flow used in the valuation.", cash_plan)

# ---------------------------------------------------------------- Sensitivity
ws = sheet("Sensitivity", "What moves the base case value", "The first table is live. The other two are snapshots: they do not change when you change an input.",
           {"A": 56, **{c: 13 for c in "BCDEFGH"}})
section(ws, 4, "Value per share: discount rate against long run growth", 8)
put(ws, "A5", "Discount rate, down. Growth after FY2036, across", bold=True)
for j, g in enumerate([0.01, 0.02, 0.03, 0.04]):
    put(ws, f"{col(2 + j)}5", g, PCT, bold=True)
B = lambda k: f"Base!$C${E[k]}:$L${E[k]}"
for i, dw in enumerate([-0.015, -0.01, 0, 0.01, 0.02]):
    R = 6 + i
    put(ws, f"A{R}", f"={I['wacc']}+({dw})", "0.00%", bold=True)
    ws[f"A{R}"].alignment = Alignment(horizontal="right")
    for j in range(4):
        c = col(2 + j)
        f37 = (f"(Base!$L${E['ebita']}*(1+{c}$5)*(1-{I['tax_rate']})+Base!$L${E['rev']}*(1+{c}$5)*"
               f"({I['depreciation_pct']}-{I['capex_pct']}-{I['acquisitions_pct']})-Base!$L${E['loans']}*{c}$5)")
        put(ws, f"{c}{R}", f"=(SUMPRODUCT({B('flow')}/(1+$A{R})^{B('t')})+{f37}/($A{R}-{c}$5)/(1+$A{R})^Base!$L${E['t']}"
            f"+{I['cash_and_investments']}-{I['debt']}+{I['mailchimp_proceeds']})/{I['diluted_shares']}", '$#,##0')
put(ws, "A11", "Growth from FY2032 to FY2036 still fades to 3%. Only the rate after FY2036 changes here.")
section(ws, 13, "SNAPSHOT from Python, December 24, 2026 base case: value per share when one input changes", 8)
header(ws, 14, ["Input and size of change", "Lower value", "Higher value", "Range"])
for i, t in tornado().iterrows():
    R = 15 + i
    put(ws, f"A{R}", t.driver)
    put(ws, f"B{R}", round(t.low, 2), '$#,##0')
    put(ws, f"C{R}", round(t.high, 2), '$#,##0')
    put(ws, f"D{R}", f"=C{R}-B{R}", '$#,##0')

R += 2
section(ws, R, "SNAPSHOT from Python, December 24, 2026 base case: only one business follows the bear case", 8)
header(ws, R + 1, ["Business that goes wrong", "Costs adjust", "Costs do not"])
soft_case, hard_case = one_business_fails(), one_business_fails(costs_adjust=False)
for i, k in enumerate(soft_case):
    put(ws, f"A{R + 2 + i}", k)
    put(ws, f"B{R + 2 + i}", round(soft_case[k], 2), '$#,##0')
    put(ws, f"C{R + 2 + i}", round(hard_case[k], 2), '$#,##0')

# ---------------------------------------------------------------- Reverse DCF
x = load_inputs()
w0 = cost_of_capital(x)["wacc"]
ws = sheet("Reverse DCF", "What the share price assumes", "Each row starts from base case FY2027, then grows revenue without Mailchimp at one constant rate to FY2036, at a constant margin.",
           {"A": 14, "B": 14, "C": 18, **{col(i): 10 for i in range(4, 14)}, "N": 14, "O": 14, "P": 14})
section(ws, 4, "Starting point", 16)
put(ws, "A5", "FY2027 revenue without Mailchimp"); put(ws, "F5", f"=Base!C{E['ex']}", USD)
put(ws, "A6", "Margin held constant (base case FY2028)"); put(ws, "F6", f"=Base!D{E['mar']}", PCT)
put(ws, "A7", "Loans to customers, FY2027"); put(ws, "F7", f"=Base!C{E['loans']}", USD)
put(ws, "A8", "Rest of FY2027 cash flow"); put(ws, "F8", f"=Base!C{E['flow']}", USD)
put(ws, "A9", "Cash after tax per dollar of revenue, before loan growth")
put(ws, "F9", f"=F6*(1-{I['tax_rate']})+{I['depreciation_pct']}-{I['capex_pct']}-{I['acquisitions_pct']}", PCT)
header(ws, 11, ["Discount rate", "Growth after FY2036", "Yearly growth FY2028 to FY2036 that gives the price", "FY2027"] +
       [f"FY{y}" for y in YEARS[1:]] + ["Later years", "Value per share", "Less price"])
R = 12
cases = [(w, tg, None) for w in (0.09, None, 0.105) for tg in (0.0, 0.01, 0.02, 0.03)]
cases += [(None, 0.0, 0.0)]
for w, tg, g in cases:
    if g == 0.0:
        put(ws, f"A{R}", "Value with no growth at all after FY2027", bold=True)
        R += 1
    put(ws, f"A{R}", f"={I['wacc']}" if w is None else w, "0.00%")
    put(ws, f"B{R}", tg, PCT)
    put(ws, f"C{R}", implied_growth(w0 if w is None else w, tg) if g is None else g, "0.00%")
    put(ws, f"D{R}", f"=$F$8/(1+$A{R})^{I['stub_midpoint_years']}", USD)
    for i in range(1, 10):
        c = col(4 + i)
        put(ws, f"{c}{R}", f"=($F$5*(1+$C{R})^{i}*$F$9-$F$7*$C{R}*(1+$C{R})^{i - 1})/(1+$A{R})^({I['fy28_midpoint_years']}+{i - 1})", USD)
    put(ws, f"N{R}", f"=($F$5*(1+$C{R})^9*(1+$B{R})*$F$9-$F$7*(1+$C{R})^9*$B{R})/($A{R}-$B{R})/(1+$A{R})^({I['fy28_midpoint_years']}+8)", USD)
    put(ws, f"O{R}", f"=(SUM(D{R}:N{R})+{I['cash_and_investments']}-{I['debt']}+{I['mailchimp_proceeds']})/{I['diluted_shares']}", PX, bold=True)
    put(ws, f"P{R}", f"=O{R}-{I['price']}", DEC)
    R += 1
RDCF_LAST, RDCF_NOG = 23, R - 1
put(ws, f"A{R + 1}", "The growth rates in column C were found by search in analysis.py. Columns D to P check them with live formulas.")
section(ws, R + 3, "The same question at other margins, at the base discount rate", 16)
header(ws, R + 4, ["Margin after FY2027", "Growth after FY2036", "Yearly growth FY2028 to FY2036 that gives the price", "FY2027"] +
       [f"FY{y}" for y in YEARS[1:]] + ["Later years", "Value per share", "Less price"])
R = RDCF_M1 = R + 5
for m in (None, FY2026_MARGIN, 0.30, 0.25):
    for tg in (0.0, 0.02, 0.03):
        put(ws, f"A{R}", "=$F$6" if m is None else "=Base!$B$%d" % E["mar"] if m == FY2026_MARGIN else m, PCT)
        put(ws, f"B{R}", tg, PCT)
        put(ws, f"C{R}", implied_growth(w0, tg, m), "0.00%")
        cash = f"($A{R}*(1-{I['tax_rate']})+{I['depreciation_pct']}-{I['capex_pct']}-{I['acquisitions_pct']})"
        put(ws, f"D{R}", f"=$F$8/(1+{I['wacc']})^{I['stub_midpoint_years']}", USD)
        for i in range(1, 10):
            put(ws, f"{col(4 + i)}{R}", f"=($F$5*(1+$C{R})^{i}*{cash}-$F$7*$C{R}*(1+$C{R})^{i - 1})/(1+{I['wacc']})^({I['fy28_midpoint_years']}+{i - 1})", USD)
        put(ws, f"N{R}", f"=($F$5*(1+$C{R})^9*(1+$B{R})*{cash}-$F$7*(1+$C{R})^9*$B{R})/({I['wacc']}-$B{R})/(1+{I['wacc']})^({I['fy28_midpoint_years']}+8)", USD)
        put(ws, f"O{R}", f"=(SUM(D{R}:N{R})+{I['cash_and_investments']}-{I['debt']}+{I['mailchimp_proceeds']})/{I['diluted_shares']}", PX, bold=True)
        put(ws, f"P{R}", f"=O{R}-{I['price']}", DEC)
        R += 1
RDCF_M2 = R - 1

# ----------------------------------------------------------------------- SOTP
ws = sheet("Parts", "Sum of the parts", "Intuit does not assign shared costs to segments. This sheet spreads them two ways, so the profit by business is an estimate.",
           {"A": 54, **{c: 15 for c in "BCDEF"}, "G": 80})
header(ws, 4, ["FY2027 base case, $ millions", "QuickBooks", "Consumer", "Mailchimp", "Total"])
put(ws, "A5", "Revenue")
put(ws, "A6", "Direct profit")
for c, k1, k2 in (("B", "gbs", "gp"), ("C", "con", "cp"), ("D", "mc", "mp")):
    put(ws, f"{c}5", f"=Base!C{E[k1]}", USD)
    put(ws, f"{c}6", f"=Base!C{E[k2]}", USD)
for q in (5, 6):
    put(ws, f"E{q}", f"=SUM(B{q}:D{q})", USD)
put(ws, "A7", "Shared cost, spread by revenue"); put(ws, "A8", "Profit after shared cost"); put(ws, "A9", "Profit after tax", bold=True)
put(ws, "A10", "Shared cost, spread by direct profit"); put(ws, "A11", "Profit after tax, second method", bold=True)
for c in "BCD":
    put(ws, f"{c}7", f"=-Base!$C${E['sh']}*{c}5/$E$5", USD)
    put(ws, f"{c}8", f"={c}6+{c}7", USD)
    put(ws, f"{c}9", f"={c}8*(1-{I['tax_rate']})", USD, bold=True)
    put(ws, f"{c}10", f"=-Base!$C${E['sh']}*{c}6/$E$6", USD)
    put(ws, f"{c}11", f"=({c}6+{c}10)*(1-{I['tax_rate']})", USD, bold=True)
for q in range(7, 12):
    put(ws, f"E{q}", f"=SUM(B{q}:D{q})", USD, bold=q in (9, 11))
put(ws, "G8", "Total ties to adjusted operating income on the Base sheet")
put(ws, "A12", "Earnings: after tax and net interest", bold=True)
put(ws, "E12", f"=E9-({si1('interest_rate_debt')}*{I['debt']}-{si1('interest_rate_cash')}*{I['cash_and_investments']})*(1-{I['tax_rate']})", USD, bold=True)
for c in "BCD":
    put(ws, f"{c}12", f"=$E$12*{c}9/$E$9", USD, bold=True)
put(ws, "G12", "Price to earnings multiples belong on this line, because they are paid by shareholders after interest")
section(ws, 13, "Price to forward earnings of comparable companies", 7)
header(ws, 14, ["Company", "Forward P/E", "Date", "Group", "", "", "Source"])
peers = rows("peers.csv")
for i, d in enumerate(peers):
    q = 15 + i
    put(ws, f"A{q}", d["company"]); put(ws, f"B{q}", float(d["forward_pe"]), MULT)
    put(ws, f"C{q}", d["as_of"]); put(ws, f"D{q}", d["group"]); put(ws, f"G{q}", d["source"])
at = {d["ticker"]: 15 + i for i, d in enumerate(peers)}
q = 15 + len(peers) + 1
section(ws, q, "Value per share under three views", 7)
header(ws, q + 1, ["$ millions", "QuickBooks multiple", "Consumer multiple", "QuickBooks value", "Consumer value", "Value per share", "Reading"])
soft, pay, hrb = f"AVERAGE(B{at['CRM']},B{at['ADBE']})", f"AVERAGE(B{at['ADP']},B{at['PAYX']})", f"B{at['HRB']}"
views = [("Both businesses priced as threatened", f"={soft}", f"={hrb}", "QuickBooks like Salesforce and Adobe, tax like H&R Block"),
         ("QuickBooks priced as a durable business", f"={pay}", f"={hrb}", "QuickBooks like ADP and Paychex, tax like H&R Block")]
for i, (label, a1, a2, note) in enumerate(views):
    R = q + 2 + i
    put(ws, f"A{R}", label); put(ws, f"B{R}", a1, MULT); put(ws, f"C{R}", a2, MULT)
    put(ws, f"D{R}", f"=B{R}*$B$12", USD); put(ws, f"E{R}", f"=C{R}*$C$12", USD)
    put(ws, f"F{R}", f"=(D{R}+E{R}+{I['mailchimp_proceeds']})/{I['diluted_shares']}", PX, bold=True)
    put(ws, f"G{R}", note)
R = q + 4
put(ws, f"A{R}", "QuickBooks multiple the share price implies")
put(ws, f"C{R}", f"={hrb}", MULT); put(ws, f"E{R}", f"=C{R}*$C$12", USD); put(ws, f"F{R}", f"={I['price']}", PX)
put(ws, f"D{R}", f"={I['price']}*{I['diluted_shares']}-{I['mailchimp_proceeds']}-E{R}", USD)
put(ws, f"B{R}", f"=D{R}/$B$12", MULT, bold=True)
put(ws, f"G{R}", "With tax and Credit Karma at the H&R Block multiple")
PARTS = q + 2
put(ws, f"A{R + 2}", "Price to earnings multiples give the value of the shares directly, so debt is not taken off again. Peer earnings leave out stock compensation and mine count it. Peer dates run from October to December 2026.")

# --------------------------------------------------------------------- Rivals
ws = sheet("Rivals", "Growth, margin and return on capital", "$ millions. Profit counts stock compensation as a cost and leaves out purchased amortization and one time items. Capital is equity plus debt less cash.",
           {"A": 38, **{col(i): 13 for i in range(2, 8)}, "H": 60})
fin = rows("peer_financials.csv")
header(ws, 4, ["", *[d["company"] for d in fin]])
put(ws, "A5", "Fiscal year ended")
for i, d in enumerate(fin):
    put(ws, f"{col(2 + i)}5", d["year_ended"]); ws[f"{col(2 + i)}5"].alignment = Alignment(horizontal="right")
fields = ["revenue", "revenue_prior", "reported_profit", "amortization_added", "other_added", "equity", "debt", "cash", "equity_prior", "debt_prior", "cash_prior"]
names = ["Revenue", "Revenue, year before", "Reported profit", "Add back purchased amortization", "Add back other items", "Equity", "Debt", "Cash and investments",
         "Equity, year before", "Debt, year before", "Cash and investments, year before"]
for k, (f, n) in enumerate(zip(fields, names)):
    put(ws, f"A{6 + k}", n)
    for i, d in enumerate(fin):
        put(ws, f"{col(2 + i)}{6 + k}", num(d[f]), USD)
put(ws, "A18", "Tax rate used for every company"); put(ws, "B18", 0.25, PCT, key=True)
for k, (n, f, fmt) in enumerate([
    ("Adjusted profit", "={c}8+{c}9+{c}10", USD), ("Growth", "={c}6/{c}7-1", PCT), ("Margin", "={c}20/{c}6", PCT),
    ("Capital", "={c}11+{c}12-{c}13", USD), ("Capital, year before", "={c}14+{c}15-{c}16", USD),
    ("Return on capital", "={c}20*(1-$B$18)/AVERAGE({c}23:{c}24)", PCT)]):
    put(ws, f"A{20 + k}", n, bold=k == 5)
    for i in range(len(fin)):
        put(ws, f"{col(2 + i)}{20 + k}", f.format(c=col(2 + i)), fmt, bold=k == 5)
section(ws, 27, "Notes on each company", 8)
for i, d in enumerate(fin):
    put(ws, f"A{28 + i}", d["company"]); put(ws, f"B{28 + i}", f"{d['note']}. {cite(d['source_id'])}")

# --------------------------------------------------------------------- History
ws = sheet("History", "Evidence from the past", "Growth split, shared costs, guidance record and cash quality.",
           {"A": 46, **{col(i): 12 for i in range(2, 14)}})
section(ws, 4, "TurboTax: volume against revenue per unit", 11)
header(ws, 5, ["", "FY2023", "FY2024", "FY2025", "FY2026"])
met = {d["metric"]: d for d in rows("operating_metrics.csv")}
def hist(R, label, key, fmt):
    put(ws, f"A{R}", label)
    for c, y in zip("BCDE", HY):
        v = num(met[key][y])
        if v is not None:
            put(ws, f"{c}{R}", v, fmt)
hist(6, "Revenue ($ millions)", "TurboTax revenue", USD)
hist(7, "US units (m)", "TurboTax US units", DEC)
hist(8, "  of which pay nothing (m, company rounding)", "TurboTax customers who pay nothing", DEC)
put(ws, "A9", "Paying units (m)")
put(ws, "A10", "Unit growth"); put(ws, "A11", "Revenue per unit growth"); put(ws, "A12", "Paying unit growth")
put(ws, "A13", "Revenue per paying unit growth"); put(ws, "A14", "Revenue growth", bold=True)
for c in "BCDE":
    put(ws, f"{c}9", f"={c}7-{c}8", DEC)
for p, c in zip("BCD", "CDE"):
    put(ws, f"{c}10", f"={c}7/{p}7-1", PCT); put(ws, f"{c}11", f"=({c}6/{c}7)/({p}6/{p}7)-1", PCT)
    put(ws, f"{c}12", f"={c}9/{p}9-1", PCT); put(ws, f"{c}13", f"=({c}6/{c}9)/({p}6/{p}9)-1", PCT)
    put(ws, f"{c}14", f"={c}6/{p}6-1", PCT, bold=True)
section(ws, 16, "QuickBooks Online: customers against revenue per customer", 11)
header(ws, 17, ["", "FY2023", "FY2024", "FY2025", "FY2026"])
hist(18, "Online Ecosystem revenue ($ millions)", "Online Ecosystem revenue", USD)
hist(19, "Paid customers, year end (m)", "Online paid customers", DEC)
put(ws, "A20", "Paid customers, average (m)"); put(ws, "A21", "Customer growth"); put(ws, "A22", "Revenue per customer growth"); put(ws, "A23", "Revenue growth", bold=True)
for p, c in zip("BCD", "CDE"):
    put(ws, f"{c}20", f"=({p}19+{c}19)/2", DEC)
for p, c in zip("CD", "DE"):
    put(ws, f"{c}21", f"={c}20/{p}20-1", PCT); put(ws, f"{c}22", f"=({c}18/{c}20)/({p}18/{p}20)-1", PCT); put(ws, f"{c}23", f"={c}18/{p}18-1", PCT, bold=True)
section(ws, 25, "Shared costs by quarter ($ millions)", 11)
Q = rows("segments_quarterly.csv")
header(ws, 26, [""] + [d["quarter"] for d in Q])
labels = [("total_revenue", "Total revenue"), ("gbs_profit", "QuickBooks direct profit"), ("consumer_profit", "Consumer direct profit"),
          ("mailchimp_profit", "Mailchimp direct profit"), ("adjusted_operating_income", "Adjusted operating income after stock compensation")]
for i, (k, lab) in enumerate(labels):
    put(ws, f"A{27 + i}", lab)
    for j, d in enumerate(Q):
        put(ws, f"{col(2 + j)}{27 + i}", float(d[k]), USD)
put(ws, "A32", "Shared costs", bold=True); put(ws, "A33", "  growth on the year"); put(ws, "A34", "Revenue growth on the year")
for j in range(len(Q)):
    c = col(2 + j)
    put(ws, f"{c}32", f"=SUM({c}28:{c}30)-{c}31", USD, bold=True)
    if j >= 4:
        p = col(2 + j - 4)
        put(ws, f"{c}33", f"={c}32/{p}32-1", PCT); put(ws, f"{c}34", f"={c}27/{p}27-1", PCT)
section(ws, 36, "First guidance of each year against the result ($ millions)", 11)
header(ws, 37, ["Fiscal year", "Revenue low", "Revenue high", "Actual", "Against midpoint", "Profit low", "Profit high", "Actual", "Against midpoint", "Comparable"])
G = rows("guidance_history.csv")
for i, d in enumerate(G):
    R = 38 + i
    put(ws, f"A{R}", "FY" + d["fiscal_year"])
    for c, k in (("B", "revenue_low"), ("C", "revenue_high"), ("D", "revenue_actual"), ("F", "profit_low"), ("G", "profit_high"), ("H", "profit_actual")):
        put(ws, f"{c}{R}", float(d[k]), USD)
    put(ws, f"E{R}", f"=D{R}/AVERAGE(B{R}:C{R})-1", PCT); put(ws, f"I{R}", f"=H{R}/AVERAGE(F{R}:G{R})-1", PCT); put(ws, f"J{R}", d["comparable"])
R = 38 + len(G)
put(ws, f"A{R}", "Average of comparable years", bold=True)
for c in "EI":
    put(ws, f"{c}{R}", f'=AVERAGEIF($J$38:$J${R - 1},"yes",{c}38:{c}{R - 1})', PCT, bold=True)
put(ws, f"A{R + 1}", "Profit here is operating income before stock compensation, the measure Intuit guided to until FY2026. No guidance was issued for FY2021.")
GUIDE_AVG = f"History!I{R}"
R += 3
section(ws, R, "Cash earnings after costs that free cash flow leaves out ($ millions)", 11)
header(ws, R + 1, ["", "FY2023", "FY2024", "FY2025", "FY2026"])
for i, (lab, f) in enumerate([
    ("Cash from operations less capital expenditure", "={cfo}+{capex}"), ("Less stock compensation", "=-{sbc}"),
    ("Less deferred tax benefit", "=-{dt}"), ("Less loans made, net", "={ln}")]):
    put(ws, f"A{R + 2 + i}", lab)
    for c in H:
        put(ws, f"{c}{R + 2 + i}", f.format(**{k: Ca(k, c) for k in ("cfo", "capex", "sbc", "dt", "ln")}), USD)
put(ws, f"A{R + 6}", "Cash earnings", bold=True)
for c in H:
    put(ws, f"{c}{R + 6}", f"=SUM({c}{R + 2}:{c}{R + 5})", USD, bold=True)
CQ = R

# --------------------------------------------------------------------- Reported
ws = sheet("Reported", "Income statement as reported", "$ millions except per share. Sources: Intuit fourth quarter results releases for FY2023 to FY2026, listed on the Sources sheet.",
           {"A": 56, "B": 12, "C": 12, "D": 12, "E": 12})
header(ws, 4, ["Line"] + HY)
for i, d in enumerate(rows("income_statement.csv")):
    put(ws, f"A{5 + i}", d["line"])
    for c, y in zip("BCDE", HY):
        v = num(d[y])
        if v is not None:
            put(ws, f"{c}{5 + i}", v, DEC if d["line"] == "Diluted EPS" else USD)

# ----------------------------------------------------------------------- Checks
ws = sheet("Checks", "Model checks", "Every line should read OK. A known gap in the filing itself is shown as KNOWN GAP.", {"A": 92, "B": 16, "C": 18})
header(ws, 4, ["Test", "Difference", "Result"])
Bc = lambda k, c="C": f"Base!{c}{E[k]}"
tests = [
    ("Balance sheet balances, FY2023 to FY2031", f"=SUMPRODUCT(ABS(Balance!B{S['Balance']['chk']}:J{S['Balance']['chk']}))", 0.5),
    ("Total assets match the filing, FY2026", f"=Balance!E{S['Balance']['ta']}-36786", 0.5),
    ("Net income matches the filing, FY2026", f"=Income!E{S['Income']['ni']}-4566", 0.5),
    ("Statement cash flow ties to the valuation, FY2027 to FY2031", f"=SUMPRODUCT(ABS(Cash!F{S['Cash']['u6']}:J{S['Cash']['u6']}))", 0.5),
    ("FY2026 revenue by business adds to the reported total", f"=Base!B{E['rev']}-Reported!E7", 0.5),
    ("FY2026 profit by business less shared cost equals adjusted operating income", f"=Base!B{E['ebita']}-6879", 0.5),
    ("Quarterly shared costs add to the FY2026 total", f"=SUM(History!F32:I32)-{I['shared_cost_fy26']}", 0.5),
    ("Base FY2027 revenue is inside guidance of 23,081 to 23,365", f"=IF(AND({Bc('rev')}>=23081,{Bc('rev')}<=23365),0,1)", 0.5),
    ("Base FY2027 profit is inside guidance of 8,063 to 8,145", f"=IF(AND({Bc('ebita')}>=8063,{Bc('ebita')}<=8145),0,1)", 0.5),
    ("Sensitivity table centre equals the base case", f"=Sensitivity!D8-Base!B{E['v_ps']}", 0.01),
    ("Reverse DCF growth rates return the share price", f"=SUMPRODUCT(ABS('Reverse DCF'!P12:P{RDCF_LAST}))", 0.05),
    ("The same at other margins", f"=SUMPRODUCT(ABS('Reverse DCF'!P{RDCF_M1}:P{RDCF_M2}))", 0.05),
    ("Parts add to base case profit", f"=Parts!E8-{Bc('ebita')}", 0.5),
    ("FY2024 cash flow lines against the reported total. The lines in the filing do not add up, by $2 million", f"=Cash!C{S['Cash']['cfo']}-SUM(Cash!C{S['Cash']['ni']}:C{S['Cash']['wc']})", None),
]
for i, (t, f, tol) in enumerate(tests):
    R = 5 + i
    put(ws, f"A{R}", t); put(ws, f"B{R}", f, DEC); put(ws, f"C{R}", f'=IF(ABS(B{R})<={tol},"OK","CHECK")' if tol else f'=IF(ABS(ABS(B{R})-2)<=0.5,"KNOWN GAP","CHECK")', bold=True)
last = 4 + len(tests)
put(ws, f"A{last + 2}", "All tests", bold=True)
put(ws, f"C{last + 2}", f'=IF(AND(COUNTIF(C5:C{last},"OK")={len(tests) - 1},COUNTIF(C5:C{last},"KNOWN GAP")=1),"OK, 1 known gap","CHECK")', bold=True)
ALL = f"Checks!C{last + 2}"

# --------------------------------------------------------------------- Sources
ws = sheet("Sources", "Sources", "Accessed December 23 and 24, 2026.", {"A": 22, "B": 60, "C": 26, "D": 13, "E": 110})
header(ws, 4, ["Id", "Title", "Publisher", "Published", "Link"])
for i, d in enumerate(rows("sources.csv")):
    for c, k in zip("ABCDE", ("id", "title", "publisher", "published", "url")):
        put(ws, f"{c}{5 + i}", d[k])

# --------------------------------------------------------------------- Summary
ws = wb["Sheet"]
ws.title = "Summary"
ws.sheet_view.showGridLines = False
for c, w in {"A": 52, "B": 15, "C": 15, "D": 15, "E": 17, "F": 60}.items():
    ws.column_dimensions[c].width = w
ws["A1"] = "Intuit (INTU): valuation model"
ws["A1"].font = Font(name="Arial", size=16, bold=True)
put(ws, "A2", "Valuation date December 24, 2026. Educational research, not investment advice.")
put(ws, "A4", "Scenario shown in the three statements", bold=True)
put(ws, "A5", "Type 1 for bear, 2 for base, 3 for bull"); put(ws, "B5", 2, "0", key=True, bold=True)
put(ws, "C5", '=CHOOSE(B5,"Bear","Base","Bull")', bold=True)
dv = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False)
ws.add_data_validation(dv); dv.add("B5")
put(ws, "A6", "All model checks"); put(ws, "B6", f"={ALL}", bold=True)
header(ws, 8, ["", "Bear", "Base", "Bull", "Weighted"])
def tri(R, label, key, c, fmt, bold=False):
    put(ws, f"A{R}", label, bold=bold)
    for cc, s in zip("BCD", ("Bear", "Base", "Bull")):
        put(ws, f"{cc}{R}", f"={s}!{c}{E[key]}", fmt, bold=bold)
tri(9, "Value per share", "v_ps", "B", '$#,##0', True)
tri(10, "Compared with the share price", "v_up", "B", PCT)
put(ws, "A11", "Probability (my judgment)")
for cc, s in zip("BCD", SCENARIOS):
    put(ws, f"{cc}11", PROBABILITY[s], "0%", key=True)
put(ws, "E9", "=SUMPRODUCT(B9:D9,B11:D11)", '$#,##0', bold=True); put(ws, "E10", f"=E9/{I['price']}-1", PCT); put(ws, "E11", "=SUM(B11:D11)", "0%")
tri(12, "FY2027 revenue ($ millions)", "rev", "C", USD)
tri(13, "FY2027 adjusted operating income ($ millions)", "ebita", "C", USD)
tri(14, "FY2031 revenue ($ millions)", "rev", "G", USD)
tri(15, "FY2031 margin", "mar", "G", PCT)
tri(16, "Share of business value from after FY2036", "v_share", "B", PCT)
section(ws, 18, "What the price says", 6)
info = [
    ("Share price, December 22, 2026", f"={I['price']}", PX, ""),
    ("Discount rate", f"={I['wacc']}", "0.00%", ""),
    ("Value with no growth at all after FY2027", f"='Reverse DCF'!O{RDCF_NOG}", '$#,##0', "Constant margin, no Mailchimp"),
    ("Growth to FY2036 the price implies, then none", "='Reverse DCF'!C16", PCT, "At the base discount rate"),
    ("Growth to FY2036 the price implies, then 3% a year", "='Reverse DCF'!C19", PCT, "At the base discount rate"),
    ("Bear case probability that makes the price fair", "=((C11*C9+D11*D9)/(C11+D11)-B19)/((C11*C9+D11*D9)/(C11+D11)-B9)", "0%", "Base and bull keep their relative weights"),
    ("QuickBooks profit multiple the price implies", f"=Parts!B{PARTS + 2}", MULT, "With Consumer at the H&R Block multiple"),
]
for i, (a1, f, fmt, note) in enumerate(info):
    put(ws, f"A{19 + i}", a1); put(ws, f"B{19 + i}", f, fmt, bold=True); put(ws, f"C{19 + i}", note)
section(ws, 33, "Weighted value with other probabilities", 6)
header(ws, 34, ["", "Bear", "Base", "Bull", "Weighted", "Against price"])
for i, p in enumerate(WEIGHTS):
    R = 35 + i
    put(ws, f"A{R}", "My weights" if i == 0 else f"Alternative {i}")
    for c, v in zip("BCD", p):
        put(ws, f"{c}{R}", f"={c}11" if i == 0 else v, "0%")
    put(ws, f"E{R}", f"=SUMPRODUCT($B$9:$D$9,B{R}:D{R})", '$#,##0', bold=True); put(ws, f"F{R}", f"=E{R}/{I['price']}-1", PCT)
section(ws, 27, "How to read this workbook", 6)
for i, t in enumerate([
    "Blue numbers are typed in. Black numbers are formulas. Green numbers come from another sheet. Yellow cells are judgments you can change.",
    "Start with Inputs and Assumptions. Bear, Base and Bull hold the forecasts and valuations.",
    "Income, Balance and Cash show the scenario picked in B5. History, Parts, Rivals and Reverse DCF hold the supporting evidence.",
    "Stock compensation is counted as a cost everywhere in the valuation.",
]):
    put(ws, f"A{28 + i}", t)

order = ["Summary", "Inputs", "Assumptions", "Bear", "Base", "Bull", "Income", "Balance", "Cash", "Statement inputs", "Reverse DCF",
         "Sensitivity", "Parts", "Rivals", "History", "Reported", "Checks", "Sources"]
wb._sheets = [wb[n] for n in order]
for ws in wb.worksheets:
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 0

if __name__ == "__main__":
    OUT.parent.mkdir(exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT}")
