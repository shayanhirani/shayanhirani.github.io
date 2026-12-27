"""The Python engine and the Excel workbook are separate versions of one model."""
import openpyxl
import pytest

import analysis as an
from model import ROOT, SCENARIOS, cost_of_capital, load_inputs, run

BOOK = ROOT / "model" / "intuit_model.xlsx"


@pytest.fixture(scope="module")
def book():
    return openpyxl.load_workbook(BOOK, data_only=True)


def find(ws, text):
    for row in ws.iter_rows(max_col=1):
        if row[0].value == text:
            return row[0].row
    raise KeyError(text)


@pytest.mark.parametrize("scenario", SCENARIOS)
def test_excel_and_python_agree(book, scenario):
    ws, r = book[scenario.capitalize()], run(scenario)
    assert ws.cell(find(ws, "Value per share"), 2).value == pytest.approx(r.per_share, abs=0.01)
    for text, key in [("Total revenue", "revenue"), ("Shared costs, including stock compensation", "shared"),
                      ("Adjusted operating income after stock compensation", "ebita"), ("Cash flow to discount", "fcf")]:
        row = find(ws, text)
        assert [ws.cell(row, c).value for c in range(3, 13)] == pytest.approx(r.lines[key], abs=0.01)


def test_every_workbook_check_passes(book):
    assert book["Summary"]["B6"].value == "OK, 1 known gap"


def test_no_formula_errors(book):
    for ws in book.worksheets:
        for row in ws.iter_rows(values_only=True):
            assert not [v for v in row if isinstance(v, str) and v.startswith("#")], ws.title


def test_implied_growth_returns_the_price():
    w = cost_of_capital(load_inputs())["wacc"]
    assert an.steady_value(an.implied_growth(w, 0.02), w, 0.02) == pytest.approx(load_inputs()["price"], abs=0.01)


def test_value_falls_when_risk_rises():
    assert run("base", wacc=0.11).per_share < run("base").per_share < run("base", wacc=0.09).per_share


def test_scenarios_are_ordered_around_the_price():
    v = an.scenario_values()
    assert v["bear"] < load_inputs()["price"] < v["base"] < v["bull"]


def test_probabilities_add_to_one():
    assert sum(an.PROBABILITY.values()) == pytest.approx(1)


def test_implied_probability_is_consistent():
    v, p = an.scenario_values(), an.implied_bear_probability()
    others = (0.45 * v["base"] + 0.20 * v["bull"]) / 0.65
    assert p * v["bear"] + (1 - p) * others == pytest.approx(load_inputs()["price"])
