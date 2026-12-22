"""Compare the report with the correct answer of the sample files."""

import sys
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
REPORT = ROOT / "output" / "sales_report.xlsx"
EXPECTED = ROOT / "data" / "expected"

expected = pd.read_csv(EXPECTED / "clean_sales.csv", parse_dates=["Date"])
result = pd.read_excel(REPORT, sheet_name="Clean data")[expected.columns]
summary = pd.read_excel(REPORT, sheet_name="Summary", header=None)
review = pd.read_excel(REPORT, sheet_name="Rows to review", header=3)
expected_review = pd.read_csv(EXPECTED / "rows_to_review.csv")

expected = expected.sort_values("Sale ID").reset_index(drop=True)
result = result.sort_values("Sale ID").reset_index(drop=True)
found = set(zip("S-" + review["Original values"].str.extract(r"(\d{5})")[0], review["Problem"]))

checks = {
    "All the clean sales are correct": len(result) == len(expected) and all(
        (abs(result[c] - expected[c]) < 0.005).all() if c in ["Quantity", "Unit price", "Total"]
        else (result[c] == expected[c]).all() for c in expected.columns),
    "The total sales are correct": abs(summary.iloc[4, 0] - expected["Total"].sum()) < 0.005,
    "The rows to review are correct": found == set(zip(expected_review["Sale ID"], expected_review["Reason"])),
}
for name, passed in checks.items():
    print("OK   " if passed else "ERROR", name)
sys.exit(0 if all(checks.values()) else 1)
