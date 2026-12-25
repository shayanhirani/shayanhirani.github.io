"""Score the dated forecasts in data/forecasts.csv once results are published.

Fill in `actual` (the reported number), `outcome` (1 if the claim came true, 0 if
not) and `actual_source`. Never edit the forecast, benchmark or probability columns
after the date in `made_on`. The git history shows whether anyone did.

Two scores:
* Error against a benchmark. The benchmark is Intuit's guidance midpoint, or last
  year's number where there is no guidance. A forecast that cannot beat it adds nothing.
* Brier score, the average of (probability - outcome) squared. Saying 50% to
  everything scores 0.25, so lower than that is useful.
"""
from __future__ import annotations

import pandas as pd

from model import ROOT


def score(path=ROOT / "data" / "forecasts.csv") -> pd.DataFrame:
    d = pd.read_csv(path)
    d["error"] = (d.forecast / d.actual - 1).abs()
    d["benchmark_error"] = (d.benchmark / d.actual - 1).abs()
    d["beat_benchmark"] = (d.error < d.benchmark_error).where(d.actual.notna())
    d["brier"] = (d.probability - d.outcome) ** 2
    return d


if __name__ == "__main__":
    d = score()
    done = d[d.outcome.notna()]
    print(d[["id", "result_due", "forecast", "benchmark", "probability", "actual", "outcome"]].to_string(index=False))
    if done.empty:
        print("\nNo results yet. The first is due with second quarter earnings in late February 2027.")
    else:
        print(f"\n{len(done)} of {len(d)} scored. Brier score {done.brier.mean():.3f} (0.25 is a coin flip).")
        print(f"Closer than the benchmark on {int(done.beat_benchmark.sum())} of {done.actual.notna().sum()}.")
