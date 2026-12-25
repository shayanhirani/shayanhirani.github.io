"""Compare the annual numbers in data/ with the SEC's own structured data.

Run by hand; it needs the internet. The SEC asks automated users to say who they
are, so set an environment variable first, for example in PowerShell:

    $env:SEC_CONTACT = "Your Name your@email.com"
    python src/check_against_sec.py
"""
from __future__ import annotations

import json
import os
import time
import urllib.request

import pandas as pd

from model import ROOT

URL = "https://data.sec.gov/api/xbrl/companyconcept/CIK0000896878/us-gaap/{}.json"
TAGS = {
    "revenue": "RevenueFromContractWithCustomerExcludingAssessedTax",
    "operating_income": "OperatingIncomeLoss",
    "net_income": "NetIncomeLoss",
    "cash_from_operations": "NetCashProvidedByUsedInOperatingActivities",
    "stock_compensation": "ShareBasedCompensation",
}


def annual_values(payload: dict) -> dict[int, float]:
    """Latest filed value for each full fiscal year, in $ millions.

    A later filing can restate an earlier year, so the most recent filing wins.
    """
    best: dict[int, tuple[str, float]] = {}
    for f in payload["units"]["USD"]:
        if "start" not in f or not f["end"].endswith("07-31"):
            continue
        days = (pd.Timestamp(f["end"]) - pd.Timestamp(f["start"])).days
        if not 360 <= days <= 370:
            continue
        year = int(f["end"][:4])
        if year not in best or f["filed"] > best[year][0]:
            best[year] = (f["filed"], f["val"] / 1e6)
    return {y: v for y, (_, v) in best.items()}


def fetch(tag: str, contact: str) -> dict:
    req = urllib.request.Request(URL.format(tag), headers={"User-Agent": contact})
    with urllib.request.urlopen(req, timeout=30) as r:
        return json.load(r)


def main() -> int:
    contact = os.environ.get("SEC_CONTACT")
    if not contact:
        print("Set SEC_CONTACT first. See the note at the top of this file.")
        return 2
    ours = pd.read_csv(ROOT / "data" / "annual_history.csv").set_index("fiscal_year")
    problems = 0
    for column, tag in TAGS.items():
        theirs = annual_values(fetch(tag, contact))
        for year, value in ours[column].dropna().items():
            if year in theirs and abs(theirs[year] - value) > 1:
                problems += 1
                print(f"{column} {year}: ours {value:,.0f}, SEC {theirs[year]:,.0f}")
        time.sleep(0.2)
    print("All values agree with the SEC" if not problems else f"{problems} differences")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
