# Intuit: competitive advantage, earnings sustainability and market-implied expectations

Equity research on Intuit Inc. (INTU), dated December 24, 2026. It asks three questions:

1. Is Intuit losing its competitive advantage?
2. Can Intuit sustain its expected profitability?
3. What expectations justify its current valuation?

**Finding.** The share price allows for a bad outcome in tax but not in QuickBooks. Base case value is $397 a share against a price of $278, with a bear case of $160 and a bull case of $603.

Start with `index.qmd`, the report. The Excel model is `model/intuit_model.xlsx`.

## Layout

| Path | Contents |
| :--- | :--- |
| `index.qmd`, `summary.qmd` | Report and one page summary |
| `governance.qmd` | Board, pay, conduct and the risk table |
| `methodology.qmd`, `appendix.qmd`, `log.qmd` | Method, sources, decisions and corrections |
| `forecast.qmd` | Dated forecasts, scored after each earnings release |
| `data/` | Inputs as CSV files, with sources |
| `src/model.py`, `src/analysis.py` | Valuation engine and the questions asked of it |
| `src/build_workbook.py` | Writes the Excel model |
| `src/validate.py`, `src/check_against_sec.py` | Data checks |
| `src/charts.py`, `src/tables.py` | Figures and tables used in the report |
| `src/scorecard.py` | Scores the forecasts |
| `tests/` | Excel against Python, a third valuation written separately, data ties, and numbers quoted in the text |

## Run it

```
python -m pip install -r requirements.txt
python run_all.py
```

The build needs no internet access. If LibreOffice is not installed, open and save the workbook in Excel once, then run `python -m pytest`.

`src/check_against_sec.py` compares the yearly figures with the SEC's data service. Its parsing is tested, but it needs an internet connection and contact details to run.

Educational research, not investment advice. The method page describes how AI assistance was used.
