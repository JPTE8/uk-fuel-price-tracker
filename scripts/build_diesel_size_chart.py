"""Flourish CSV: extra diesel cost per car and per van since 2 Mar 2026, by size.

Fuel use per size from the DESNZ 2026 GHG conversion factors (flat file, revised 31 Jul
2026), Scope 1 kg CO2e per km divided by kg CO2e per litre of diesel (average biofuel
blend) - the route UK_Diesel_Premium.xlsx already uses for its average van (Params
C16:C18):
- cars: Passenger vehicles > Cars (by size) > Small / Medium / Large / Average > Diesel
- vans: Delivery vehicles > Vans > Class I / II / III / Average (up to 3.5 tonnes) > Diesel

Each vehicle type keeps the workbook's own basis (Calc_PerVehicle), so the averages
reproduce its figures exactly:
- cars: 10,000 km/yr (T&E), pump price incl. duty and VAT (column M)
- vans: 19,391 km/yr (DfT traffic / licensed LGVs, Params C15), ex-VAT incl. duty
  (columns E, F, D), as VAT-registered operators reclaim VAT

Prices and the window come from the workbook's cached values, so open and save it in
Excel after any rebuild first. Pump prices only: no HMRC volumes, so nothing here rests
on estimated weeks.

Writes fuel_prices/diesel_premium/FL_Diesel_Premium_By_Size.csv (+ .txt paste copy).

Run: uv run --with openpyxl python scripts/build_diesel_size_chart.py
"""
import csv
import warnings
from pathlib import Path

import openpyxl

ROOT = Path(__file__).resolve().parent.parent
WB = ROOT / "fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx"
GHG = ROOT / "data" / "diesel_premium" / "ghg-conversion-factors-2026-flat-format-revised.xlsx"
OUT = ROOT / "fuel_prices/diesel_premium"

# (DESNZ level 2, DESNZ level 3, chart label, size definition, how common)
# Car bands and registration shares: DESNZ 2026 methodology paper, Table 13 (SMMT, 2008-2025).
# Van classes (reference weight) and share of diesel van km: methodology paper, Table 20.
SIZES = [
    ("Cars (by size)", "Small car", "Small car", "Engine under 1.7 litres", "39% of diesel cars registered 2008-25"),
    ("Cars (by size)", "Medium car", "Medium car", "Engine 1.7 to 2.0 litres", "41% of diesel cars registered 2008-25"),
    ("Cars (by size)", "Large car", "Large car", "Engine over 2.0 litres", "20% of diesel cars registered 2008-25"),
    ("Cars (by size)", "Average car", "Average diesel car", "All diesel cars", "All diesel cars"),
    ("Vans", "Class I (up to 1.305 tonnes)", "Small van", "Class I, up to 1.305 t", "2% of diesel van mileage"),
    ("Vans", "Class II (1.305 to 1.74 tonnes)", "Medium van", "Class II, 1.305 to 1.74 t", "24% of diesel van mileage"),
    ("Vans", "Class III (1.74 to 3.5 tonnes)", "Large van", "Class III, 1.74 to 3.5 t", "74% of diesel van mileage"),
    ("Vans", "Average (up to 3.5 tonnes)", "Average diesel van", "All diesel vans up to 3.5 t", "All diesel vans"),
]
L_PER_100KM_TO_UK_MPG = 282.481

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# DESNZ factors (Scope 1, total kg CO2e)
per_km, per_litre = {}, None
for row in openpyxl.load_workbook(GHG, read_only=True, data_only=True)["Factors by Category"].iter_rows(values_only=True):
    scope, l1, l2, l3, _, col, uom, unit, val = row[1:10]
    if unit != "kg CO2e" or scope != "Scope 1":
        continue
    if l1 in ("Passenger vehicles", "Delivery vehicles") and col == "Diesel" and uom == "km":
        per_km[(l2, l3)] = float(val)
    if (l1, l3, uom) == ("Fuels", "Diesel (average biofuel blend)", "litres"):
        per_litre = float(val)

wb = openpyxl.load_workbook(WB, data_only=True)
pv, params = wb["Calc_PerVehicle"], wb["Params"]
cols = {c: [pv.cell(r, c).value for r in range(40, 70)] for c in (2, 3, 4, 5, 6, 13)}
if any(v is None for c in (3, 4, 5, 6, 13) for v in cols[c]):
    raise SystemExit("No cached values - open and save UK_Diesel_Premium.xlsx in Excel first.")
in_window = cols[3]
n_weeks = sum(in_window)
window_weeks = [d for d, w in zip(cols[2], in_window) if w]
# Summed weekly extra pence per litre over the window
car_p = sum(w * m for w, m in zip(in_window, cols[13]))  # pump, incl. duty and VAT (col M)
van_p = sum(w * (e - f * d) for w, d, e, f in zip(in_window, cols[4], cols[5], cols[6]))  # ex-VAT (col G)
car_km = pv["D28"].value
van_km = params["C15"].value


def extra_cost(l_per_100km, km, summed_p):
    """Calc_PerVehicle D31 / H column: litres per week x summed weekly extra p/L / 100."""
    return km * 7 / 365 * l_per_100km / 100 * summed_p / 100


rows = []
for l2, l3, label, size, common in SIZES:
    is_van = l2 == "Vans"
    km, p = (van_km, van_p) if is_van else (car_km, car_p)
    l100 = per_km[(l2, l3)] / per_litre * 100
    gbp = extra_cost(l100, km, p)
    rows.append([label, f"{gbp:.0f}", "Van" if is_van else "Car", size, common,
                 f"{l100:.1f}", f"{L_PER_100KM_TO_UK_MPG / l100:.0f}", f"{km:,.0f}",
                 f"{gbp / n_weeks:.2f}", f"{p / n_weeks:.1f}",
                 "excl. VAT (reclaimed), incl. duty" if is_van else "incl. duty and VAT"])

# Checks
checks = 0
assert all((l2, l3) in per_km for l2, l3, *_ in SIZES) and per_litre == 2.58354; checks += 1
assert abs(params["C17"].value - per_litre) < 1e-9; checks += 1  # same per-litre factor as the workbook
assert abs(params["C16"].value - per_km[("Vans", "Average (up to 3.5 tonnes)")]) < 1e-9; checks += 1  # same file
assert abs(per_km[("Vans", "Average (up to 3.5 tonnes)")] / per_litre * 100 - params["C18"].value) < 1e-9; checks += 1
assert abs(extra_cost(pv["D29"].value, car_km, car_p) - pv["D31"].value) < 1e-9; checks += 1  # car £122 (T&E 6.91)
assert abs(extra_cost(pv["E29"].value, pv["E28"].value, car_p) - pv["E31"].value) < 1e-9; checks += 1  # car UK column
assert abs(extra_cost(params["C18"].value, van_km, van_p) - pv["D18"].value) < 1e-9; checks += 1  # van £284
assert abs(van_p - sum(pv.cell(r, 8).value for r in range(40, 70)) * 100
           / (van_km * 7 / 365 * params["C18"].value / 100)) < 1e-9; checks += 1  # van col H
for l2 in ("Cars (by size)", "Vans"):
    sizes = [per_km[(a, b)] for a, b, *_ in SIZES if a == l2]
    assert sizes[0] < sizes[1] < sizes[2] and sizes[0] < sizes[3] < sizes[2]; checks += 1
assert window_weeks[0].date().isoformat() == "2026-03-02" and n_weeks == 29; checks += 1
assert pv["D7"].value == window_weeks[-1]; checks += 1  # window end = Params C8

header = ["Vehicle", "Extra diesel cost since 2 Mar (£)", "Type", "Size", "How common",
          "Fuel use (L/100km)", "Fuel economy (mpg)", "Distance (km a year)", "Extra per week (£)",
          "Extra per litre, average (p)", "Price basis"]
OUT.mkdir(parents=True, exist_ok=True)
for ext, delim in (("csv", ","), ("txt", "\t")):
    with open(OUT / f"FL_Diesel_Premium_By_Size.{ext}", "w", newline="", encoding="utf-8") as f:
        csv.writer(f, delimiter=delim).writerows([header] + rows)

print(f"Window: w/c {window_weeks[0]:%d %b} - w/c {window_weeks[-1]:%d %b %Y} ({n_weeks} weeks); "
      f"avg extra {car_p / n_weeks:.2f} p/L incl. VAT (cars), {van_p / n_weeks:.2f} p/L ex-VAT (vans)")
for r in rows:
    print(r)
print(f"{checks} checks passed")
