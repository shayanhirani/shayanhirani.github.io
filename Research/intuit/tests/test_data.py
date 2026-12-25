import pandas as pd
import pytest

import analysis as an
from check_against_sec import annual_values
from model import ROOT
from scorecard import score
from validate import checks


@pytest.mark.parametrize("name, difference, tolerance", checks())
def test_statement_ties(name, difference, tolerance):
    assert abs(difference) <= tolerance


def test_growth_split_adds_up():
    for d in [*an.turbotax_split().values(), an.quickbooks_split()]:
        assert (d.volume + d.rate + d.cross).tolist() == pytest.approx(d.revenue.tolist())


def test_guidance_was_beaten_on_profit_in_every_comparable_year():
    g = an.guidance_record()
    g = g[g.comparable == "yes"]
    assert len(g) == 7 and g.profit_beat.all()
    assert g[~g.revenue_beat].fiscal_year.tolist() == [2023]


def test_sec_reader_keeps_the_latest_filing_and_full_years_only():
    def item(start, end, val, filed):
        return {"start": start, "end": end, "val": val, "filed": filed}
    payload = {"units": {"USD": [
        item("2017-08-01", "2018-07-31", 5_964e6, "2018-08-31"),
        item("2017-08-01", "2018-07-31", 6_025e6, "2019-08-30"),
        item("2018-05-01", "2018-07-31", 988e6, "2018-08-31"),
    ]}}
    assert annual_values(payload) == {2018: 6025.0}


def test_scorecard(tmp_path):
    d = pd.read_csv(ROOT / "data" / "forecasts.csv").head(2)
    d["actual"] = d["actual"].astype(float); d["outcome"] = d["outcome"].astype(float)
    d.loc[0, ["actual", "outcome"]] = [1170, 1]
    d.to_csv(tmp_path / "f.csv", index=False)
    s = score(tmp_path / "f.csv")
    assert s.loc[0, "brier"] == pytest.approx(0.09)
    assert bool(s.loc[0, "beat_benchmark"])
    assert pd.isna(s.loc[1, "brier"])


def test_no_medium_risk_alone_takes_base_value_to_the_price():
    d = an.risk_effects()
    gap = an.load_inputs()["price"] - an.scenario_values()["base"]
    assert (d[d.likelihood == "Medium"].effect > gap).all()
    assert d.effect["R2"] < gap
    assert (d.effect < 0).all()
