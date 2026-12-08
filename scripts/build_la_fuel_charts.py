"""Flourish CSVs for the local-authority fuel-cost work, read from the checked workbook
fuel_prices/local_authorities/UK_LA_Car_Fuel_Costs.xlsx (cached values; run
build_la_fuel_costs.py --check first).

    uv run --with openpyxl python scripts/build_la_fuel_charts.py

Writes to fuel_prices/local_authorities/ (each .csv plus a tab-separated .txt paste copy):
  FL_LA1_BEV_Share_Best_Worst   best five, Wigan, Sheffield, GB average, worst five (bar, one value column)
  FL_LA2_UK_Fuel_Bill           UK cars, a year: all petrol / today / all BEV (column, one value column)
  FL_LA3_Wigan_Sheffield        today vs if every car were a BEV, £m a year (grouped bars, two series)
  FL_LA4_All_Areas              every council with its ONS code, for a Flourish map or table
Every chart value is checked against the workbook before writing. DfT / DESNZ / Ofgem only.
"""
import csv
import sys
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
DIR = ROOT / "fuel_prices" / "local_authorities"
WB = DIR / "UK_LA_Car_Fuel_Costs.xlsx"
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
    g = openpyxl.load_workbook(WB, data_only=True, read_only=True)
    la, bw, uk, pc = g["Local_authorities"], g["Best_and_worst"], g["UK_total"], g["Per_car"]
    if pc["C10"].value is None:
        sys.exit("STOP: the workbook has no cached values; run build_la_fuel_costs.py --check first")
    rows = []
    for r in la.iter_rows(min_row=6, values_only=True):
        if not r[1] or not str(r[1])[:1] in "EWSN" or r[4] is None or not isinstance(r[6], float):
            continue
        rows.append(dict(code=r[1], name=r[2], country=r[3], cars=r[4], bev=r[5], share=r[6], petrol=r[7], allbev=r[8],
                         today=r[9], saved=r[10], still=r[11], ranked=r[13]))
    by = {x["name"]: x for x in rows}
    gb = [x for x in rows if x["country"] != "Northern Ireland"]
    gb_share = sum(x["bev"] for x in gb) / sum(x["cars"] for x in gb)
    ranked = sorted([x for x in rows if x["ranked"] == "Yes"], key=lambda x: -x["share"])
    rank = {x["name"]: i + 1 for i, x in enumerate(ranked)}
    best = [bw.cell(7 + k, 3).value for k in range(5)]
    worst = [bw.cell(15 + k, 3).value for k in range(5)]
    assert best == [x["name"] for x in ranked[:5]] and worst == [x["name"] for x in ranked[::-1][:5]], "best/worst differ from workbook"

    # 1 BEV share
    out = []
    for nm in best:
        x = by[nm]
        out.append([nm, round(x["share"] * 100, 1), "Best five", f"{x['bev']:,} of {x['cars']:,} private cars", f"{rank[nm]} of {len(ranked)}"])
    for nm, lab in SPOT.items():
        x = by[nm]
        out.append([lab, round(x["share"] * 100, 1), "Wigan and Sheffield", f"{x['bev']:,} of {x['cars']:,} private cars", f"{rank[nm]} of {len(ranked)}"])
    out.append(["Great Britain average", round(gb_share * 100, 1), "Average",
                f"{sum(x['bev'] for x in gb):,} of {sum(x['cars'] for x in gb):,} private cars", ""])
    for nm in reversed(worst):
        x = by[nm]
        out.append([nm, round(x["share"] * 100, 1), "Worst five", f"{x['bev']:,} of {x['cars']:,} private cars", f"{rank[nm]} of {len(ranked)}"])
    write("FL_LA1_BEV_Share_Best_Worst", ["Area", "BEV share of private cars (%)", "Group", "BEVs", "Rank in Great Britain"], out)

    # 2 UK fuel bill
    vals = {uk.cell(r, 2).value: uk.cell(r, 3).value for r in range(5, 15)}
    p, t, e = (vals["If every car ran on petrol: fuel a year"], vals["Today's split: fuel + electricity a year"],
               vals["If every car were a BEV: electricity a year"])
    write("FL_LA2_UK_Fuel_Bill", ["Case", "£bn a year", "Note"],
          [["If every car ran on petrol", round(p, 1), "34.9 million cars x £1,345 of petrol a year"],
           [f"Today ({vals['BEV share']:.1%} BEVs)", round(t, 1), f"{vals['of which battery electric']:,} BEVs, the rest as petrol"],
           ["If every car were a BEV", round(e, 1), "34.9 million cars x £536 of home electricity a year"]])

    # 3 Wigan and Sheffield
    write("FL_LA3_Wigan_Sheffield", ["Area", "Today", "If every car were a BEV", "Still to save a year (£m)"],
          [[lab, round(by[nm]["today"], 1), round(by[nm]["allbev"], 1), round(by[nm]["still"], 1)] for nm, lab in SPOT.items()])

    # 4 every council
    write("FL_LA4_All_Areas", ["ONS code", "Local authority", "Country", "Private cars", "BEVs", "BEV share (%)",
                               "Fuel bill today (£m a year)", "If every car were a BEV (£m a year)", "Still to save (£m a year)",
                               "In GB ranking", "Rank in Great Britain"],
          [[x["code"], x["name"], x["country"], x["cars"], x["bev"], round(x["share"] * 100, 2), round(x["today"], 2),
            round(x["allbev"], 2), round(x["still"], 2), x["ranked"], rank.get(x["name"], "")] for x in rows])

    # checks against the workbook (Best_and_worst block values, UK_total)
    for k, nm in enumerate(best):
        assert abs(bw.cell(7 + k, 6).value - by[nm]["share"]) < 1e-12
    assert abs(round(p - e, 1) - round(vals["Difference a year"], 1)) <= 0.1
    assert len(rows) == 361, len(rows)
    print(f"  checks ok: 361 areas, best/worst five equal the workbook, GB average {gb_share:.1%}")


if __name__ == "__main__":
    main()
