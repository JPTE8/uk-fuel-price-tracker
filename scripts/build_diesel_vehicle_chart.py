"""Flourish CSV: UK road diesel premium by vehicle type, measured vs estimated.

Reads cached values from fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx (Calc_Economy), so open and
save the workbook in Excel after any rebuild first. Writes
fuel_prices/diesel_premium/FL_Diesel_Premium_By_Vehicle.csv (+ .txt paste copy).

The vehicle split is the workbook's own: ECUK 2023 diesel shares applied uniformly,
so measured and estimated parts per vehicle are the totals x the same share.

Run: uv run --with openpyxl python scripts/build_diesel_vehicle_chart.py
"""
import csv
import warnings
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
WB = ROOT / "fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx"
OUT = ROOT / "fuel_prices/diesel_premium"

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
ws = openpyxl.load_workbook(WB, data_only=True)["Calc_Economy"]

total = ws["B10"].value
estimated = ws["E15"].value
measured = ws["E16"].value
per_day = ws["E10"].value
window = ws["B7"].value
if None in (total, estimated, measured, per_day):
    raise SystemExit("No cached values - open and save UK_Diesel_Premium.xlsx in Excel first.")

rows = []
for r in range(21, 25):
    label, share, gbp, gbp_day = (ws.cell(r, c).value for c in (2, 4, 5, 6))
    rows.append(dict(label=label, share=share, gbp=gbp, gbp_day=gbp_day))
rows.sort(key=lambda x: -x["gbp"])

# Checks
assert [x["label"] for x in rows] == ["Cars", "HGVs", "Vans (LGVs)", "Buses and coaches"], rows
assert abs(sum(x["share"] for x in rows) - 1) < 1e-9
assert abs(sum(x["gbp"] for x in rows) - total) < 1e-6
assert abs(measured + estimated - total) < 1e-6
for x in rows:
    assert abs(x["gbp"] - total * x["share"]) < 1e-6
    assert abs(x["gbp"] / x["gbp_day"] - total / per_day) < 1e-6

header = ["Vehicle type", "Measured volumes (to 28 Jun)", "Estimated volumes (29 Jun - 20 Sep)",
          "Total £m", "£m per day", "Share of road diesel"]
out_rows = []
for x in rows:
    out_rows.append([
        x["label"],
        f"{measured * x['share']:.1f}",
        f"{estimated * x['share']:.1f}",
        f"{x['gbp']:,.0f}",
        f"{x['gbp_day']:.1f}",
        f"{x['share']:.0%}",
    ])

OUT.mkdir(parents=True, exist_ok=True)
for ext, delim in (("csv", ","), ("txt", "\t")):
    with open(OUT / f"FL_Diesel_Premium_By_Vehicle.{ext}", "w", newline="", encoding="utf-8") as f:
        csv.writer(f, delimiter=delim).writerows([header] + out_rows)

print(window)
print(f"Total £{total:,.0f}m, measured £{measured:,.0f}m, estimated £{estimated:,.0f}m "
      f"({estimated / total:.1%})")
for r in out_rows:
    print(r)
print("7 checks passed")
