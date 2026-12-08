"""Flourish CSVs for the petrol fact sheet: the local-authority fuel-cost figures at 7,000 MILES a car a year
(user's choice 2026-11-10: the UK average), instead of the workbook's 10,000 km.

    uv run --with openpyxl python scripts/build_la_fuel_charts_7k.py

Reads the checked workbook fuel_prices/local_authorities/UK_LA_Car_Fuel_Costs.xlsx (cached values, 10,000 km,
prices w/c 2 Nov 2026) and does NOT change it. Every cost is distance x fuel use x price, so each pound figure
scales exactly by 11,265.408 km / 10,000 km; the per-car costs are also recomputed from the Per_car inputs and
must agree. Shares and ranks do not depend on mileage.

Writes to fuel_prices/local_authorities/ (each .csv plus a tab-separated .txt paste copy):
  FL_LA5_7k_Per_Car        one car for a year: petrol vs BEV charged at home (column, one value column)
  FL_LA6_7k_UK_Fuel_Bill   UK cars, a year: all petrol / today / all BEV (column, one value column)
  FL_LA7_7k_Wigan_Sheffield  today vs if every car were a BEV, £m a year (grouped bars, two series)
DfT / DESNZ / Ofgem only.
"""
import csv
import sys
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
DIR = ROOT / "fuel_prices" / "local_authorities"
WB = DIR / "UK_LA_Car_Fuel_Costs.xlsx"
KM = 7000 * 1.609344          # 11,265.408 km
SPOT = {"Wigan": "Wigan (Makerfield)", "Sheffield": "Sheffield (Sheffield Heeley)"}


def write(name, header, rows):
    for ext, delim in ((".csv", ","), (".txt", "\t")):
        with open(DIR / f"{name}{ext}", "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f, delimiter=delim)
            w.writerow(header)
            for r in rows:
                w.writerow(["" if v is None else v for v in r])
    print(f"  wrote {name}.csv / .txt ({len(rows)} rows)")


def main():
    g = openpyxl.load_workbook(WB, data_only=True)
    la, uk, pc = g["Local_authorities"], g["UK_total"], g["Per_car"]
    inp = {}
    for r in pc.iter_rows(values_only=True):
        r = [c for c in r if c is not None]
        if r and isinstance(r[0], str) and len(r) > 1:
            inp[r[0]] = r[1]
    km0 = inp["Distance a car drives a year"]
    if km0 != 10000 or inp.get("Step 1. A year of petrol") is None:
        sys.exit("STOP: workbook is not at 10,000 km or has no cached values; run build_la_fuel_costs.py --check first")
    f = KM / km0

    # per car, recomputed from the inputs at 7,000 miles
    pet = KM * inp["Average petrol car fuel use"] / 100 * inp["Petrol pump price"] / 100
    bev = KM * inp["Average BEV electricity use"] * inp["Home electricity price"] / 100
    assert abs(pet - inp["Step 1. A year of petrol"] * f) < 1e-6 and abs(bev - inp["Step 2. A year of electricity, BEV at home"] * f) < 1e-6
    sv = pet - bev

    # 5 per car
    write("FL_LA5_7k_Per_Car", ["Car", "£ a year", "Note"],
          [["Petrol car", round(pet), f"11,265 km (7,000 miles) x {inp['Average petrol car fuel use']:.2f} L/100 km x {inp['Petrol pump price']:.2f}p a litre"],
           ["BEV charged at home", round(bev), f"11,265 km (7,000 miles) x {inp['Average BEV electricity use']:.3f} kWh/km x {inp['Home electricity price']:.2f}p a kWh"]])

    # 6 UK
    vals = {}
    for r in uk.iter_rows(values_only=True):
        r = [c for c in r if c is not None]
        if r and isinstance(r[0], str) and len(r) > 1:
            vals[r[0]] = r[1]
    cars, bevs = vals["Licensed cars, UK"], vals["of which battery electric"]
    p_all, b_all = cars * pet / 1e9, cars * bev / 1e9
    today = ((cars - bevs) * pet + bevs * bev) / 1e9
    assert abs(p_all - vals["If every car ran on petrol: fuel a year"] * f) < 1e-6
    assert abs(today - vals["Today's split: fuel + electricity a year"] * f) < 1e-6
    write("FL_LA6_7k_UK_Fuel_Bill", ["Case", "£bn a year", "Note"],
          [["If every car ran on petrol", round(p_all, 1), f"{cars / 1e6:.1f} million cars x £{pet:,.0f} of petrol a year"],
           [f"Today ({bevs / cars:.1%} BEVs)", round(today, 1), f"{bevs:,} BEVs, the rest as petrol"],
           ["If every car were a BEV", round(b_all, 1), f"{cars / 1e6:.1f} million cars x £{bev:,.0f} of home electricity a year"]])

    # 7 Wigan and Sheffield (private cars)
    by = {}
    for r in la.iter_rows(values_only=True):
        r = list(r)
        while r and r[0] is None:
            r = r[1:]
        if r and r[1] in SPOT:
            by[r[1]] = dict(cars=r[3], bev=r[4], today=r[8], allbev=r[7], still=r[10])
    out = []
    for nm, lab in SPOT.items():
        x = by[nm]
        t = ((x["cars"] - x["bev"]) * pet + x["bev"] * bev) / 1e6
        a = x["cars"] * bev / 1e6
        s = (x["cars"] - x["bev"]) * sv / 1e6
        assert abs(t - x["today"] * f) < 1e-6 and abs(a - x["allbev"] * f) < 1e-6 and abs(s - x["still"] * f) < 1e-6
        out.append([lab, round(t, 1), round(a, 1), round(s, 1)])
    write("FL_LA7_7k_Wigan_Sheffield", ["Area", "Today", "If every car were a BEV", "Still to save a year (£m)"], out)

    # 8 dot plot (Flourish Scatter, beeswarm): every ranked GB council (10,000+ private cars), private cars
    allr = []
    for r in la.iter_rows(values_only=True):
        r = list(r)
        while r and r[0] is None:
            r = r[1:]
        if r and isinstance(r[0], str) and len(r[0]) == 9 and r[0][0] in "ENSW" and r[0][1:].isdigit():
            allr.append(r)
    assert len(allr) == 361, len(allr)
    gb = [r for r in allr if r[2] != "Northern Ireland"]
    gb_avg = sum(r[4] for r in gb) / sum(r[3] for r in gb) * 100
    ranked = sorted([r for r in allr if r[12] == "Yes"], key=lambda r: -r[5])
    assert len(ranked) == 348, len(ranked)
    n = len(ranked)
    dots = []
    for i, r in enumerate(ranked, 1):
        name = SPOT.get(r[1], r[1])
        grp = "Top five" if i <= 5 else "Bottom five" if i > n - 5 else "Wigan and Sheffield" if r[1] in SPOT else "Other councils"
        t = ((r[3] - r[4]) * pet + r[4] * bev) / 1e6
        s = (r[3] - r[4]) * sv / 1e6
        assert abs(s - r[10] * f) < 1e-6 and abs(t - r[8] * f) < 1e-6
        dots.append([name, grp, "Councils", round(r[5] * 100, 2), r[3], r[4], f"{i} of {n}", round(t, 1), round(s, 1)])
    # highlighted rows last, so Flourish draws them on top
    order = {"Other councils": 0, "Top five": 1, "Bottom five": 1, "Wigan and Sheffield": 2}
    dots.sort(key=lambda d: order[d[1]])
    assert sum(d[1] == "Wigan and Sheffield" for d in dots) == 2
    write("FL_LA8_7k_Council_Dots", ["Council", "Group", "Row", "BEV share of private cars (%)", "Private cars", "BEVs",
                                     "Rank in Great Britain", "Fuel bill today (£m a year)", "Still to save (£m a year)"], dots)
    print(f"  dot plot: {n} councils, GB average {gb_avg:.2f}% of private cars, still to save £{sum(d[8] for d in dots) / 1e3:.1f}bn")

    # 9 savings dot plot (user 2026-11-10: "the whole point is the cost savings from BEVs"): each council twice,
    # saved a year by today's BEVs vs would save a year if every car were a BEV, £m, log axis in Flourish
    ROW_T, ROW_A = "Saved today", "If all switched"
    sav = []
    for i, r in enumerate(ranked, 1):
        name = SPOT.get(r[1], r[1])
        saved, still = r[4] * sv / 1e6, (r[3] - r[4]) * sv / 1e6
        assert abs(still - r[10] * f) < 1e-6 and abs(saved - r[9] * f) < 1e-6
        for row, v in ((ROW_T, saved), (ROW_A, still)):
            grp = "Wigan and Sheffield" if r[1] in SPOT else row
            sav.append([name, row, grp, round(v, 1), r[3]])
    sav.sort(key=lambda d: d[2] == "Wigan and Sheffield")
    tot_t = sum(d[3] for d in sav if d[1] == ROW_T) / 1e3
    tot_a = sum(d[3] for d in sav if d[1] == ROW_A) / 1e3
    assert len(sav) == 2 * n and abs(tot_a - sum(d[8] for d in dots) / 1e3) < 0.02
    write("FL_LA9_7k_Savings_Dots", ["Council", "Row", "Group", "£m a year", "Private cars"], sav)  # slim: inline Flourish upload
    print(f"  savings dots: {n} councils x 2; saved today £{tot_t:.2f}bn a year, if every car switched £{tot_a:.2f}bn "
          f"({tot_a / tot_t:.1f}x)")

    print(f"  checks ok: 7,000 miles = {KM:,.1f} km (x{f:.5f}); per car petrol £{pet:,.2f}, BEV £{bev:,.2f}, saving £{sv:,.2f}; "
          f"UK difference £{p_all - b_all:.2f}bn")


if __name__ == "__main__":
    main()
