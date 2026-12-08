"""BEV uptake vs deprivation and household income, by council (added 2026-11-10, user's request).

    uv run --with openpyxl python scripts/build_la_deprivation.py

Inputs (all official, downloaded 10 Nov 2026):
  data/la_cars/veh0105.ods, veh0142.ods       DfT licensed cars / plug-in cars by keepership, by council, quarterly
  data/la_cars/deprivation/IoD2025_File10_LAD_summaries_lower_tier_v2.xlsx   MHCLG English IoD 2025 (England only)
  data/la_cars/deprivation/ONS_GDHI_local_authorities_1997to2024.xlsx       ONS GDHI per head, 2024 (provisional), UK
  fuel_prices/local_authorities/UK_LA_Car_Fuel_Costs.xlsx (Per_car inputs) for the yearly saving per BEV

BASIS: ALL licensed cars as DVLA registers them (VEH0105/VEH0142 Total keepership) - the user's default (memory
use-all-cars-not-private). Company cars sit at leasing/fleet addresses, so every result is also given WITHOUT the
"fleet hubs" (councils where company cars are more than 25% of registered cars, about twice the UK's 11.8%).
Councils: Great Britain lower-tier councils with 10,000+ registered cars.
Savings: 7,000 miles a car a year (user's choice for the fact sheet), BEV charged at home vs petrol, w/c 2 Nov 2026.

Writes fuel_prices/local_authorities/deprivation/ (each FL_ .csv with a tab-separated .txt):
  LA_Deprivation_BEV_all_councils.csv   every council with all inputs (reference table)
  FL_DEP1_BEV_by_IMD_decile             England: BEV share + growth by deprivation tenth (with / without fleet hubs)
  FL_DEP2_IMD_scatter                   England: each council, IMD average score vs BEV share
  FL_DEP3_BEV_by_income_decile          GB: BEV share + growth by household income per head tenth
  FL_DEP4_income_scatter                GB: each council, income per head vs BEV share
"""
import csv
import math
import statistics as st
import sys
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
from build_la_fuel_costs import ods_rows, LOWER  # noqa: E402

SRC = ROOT / "data" / "la_cars"
DEP = SRC / "deprivation"
OUT = ROOT / "fuel_prices" / "local_authorities" / "deprivation"
WB = ROOT / "fuel_prices" / "local_authorities" / "UK_LA_Car_Fuel_Costs.xlsx"
NOW, YEAR_AGO = "2026 Q2", "2025 Q2"
KM = 7000 * 1.609344
HUB = 0.25          # company cars > 25% of registered cars = fleet hub
MIN_CARS = 10000
SPOT = {"Wigan": "Wigan (Makerfield)", "Sheffield": "Sheffield (Sheffield Heeley)"}


def stop(msg):
    sys.exit("STOP: " + msg)


def load_dft(fname, sheet, fuel, scale):
    """{code: {"name", (keep, quarter): value}} for GB/NI lower-tier councils and the UK."""
    out, hdr = {}, None
    for v in ods_rows(SRC / fname, sheet):
        if hdr is None:
            if v and v[0] == "Units":
                hdr = v
                if hdr[7] != NOW:
                    stop(f"{fname} latest quarter is {hdr[7]}, expected {NOW}")
            continue
        if len(v) < 8 or v[1] != "Cars" or v[2] != fuel or v[3] not in ("Private", "Total"):
            continue
        code = v[5]
        if code[:3] not in LOWER and v[6] != "United Kingdom":
            continue
        d = out.setdefault(code, {"name": v[6]})
        for q in (NOW, YEAR_AGO):
            i = hdr.index(q)
            d[(v[3], q)] = float(v[i]) * scale
    return out


def per_car():
    g = openpyxl.load_workbook(WB, data_only=True)
    inp = {}
    for r in g["Per_car"].iter_rows(values_only=True):
        r = [c for c in r if c is not None]
        if r and isinstance(r[0], str) and len(r) > 1:
            inp[r[0]] = r[1]
    pet = KM * inp["Average petrol car fuel use"] / 100 * inp["Petrol pump price"] / 100
    bev = KM * inp["Average BEV electricity use"] * inp["Home electricity price"] / 100
    assert abs(pet - bev - 911.4965) < 0.01, pet - bev
    return pet - bev


def load_imd():
    g = openpyxl.load_workbook(DEP / "IoD2025_File10_LAD_summaries_lower_tier_v2.xlsx", read_only=True, data_only=True)
    rows = list(g["IMD"].iter_rows(values_only=True))
    h = [str(c).strip() if c else "" for c in rows[0]]
    ix = {k: h.index(k) for k in ("Local Authority District code (2024)", "IMD - Average score", "IMD - Rank of average score",
                                   "IMD - Proportion of LSOAs in most deprived 10% nationally")}
    out = {}
    for r in rows[1:]:
        if r[0]:
            out[r[0]] = {"imd_score": r[ix["IMD - Average score"]], "imd_rank": r[ix["IMD - Rank of average score"]],
                         "imd_10pct": r[ix["IMD - Proportion of LSOAs in most deprived 10% nationally"]]}
    if len(out) != 296:
        stop(f"IoD 2025 should list 296 English councils, found {len(out)}")
    return out


def load_gdhi():
    g = openpyxl.load_workbook(DEP / "ONS_GDHI_local_authorities_1997to2024.xlsx", read_only=True, data_only=True)
    rows = list(g["Table 3"].iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows) if r and r[1] == "LAD code")
    h = [str(c) for c in rows[hi]]
    if "2024" not in h:
        stop("GDHI Table 3 has no 2024 column")
    j = h.index("2024")
    return {r[1]: float(r[j]) for r in rows[hi + 1:] if r and r[1] and isinstance(r[j], (int, float))}


def write(name, header, rows, txt=True):
    OUT.mkdir(parents=True, exist_ok=True)
    for ext, delim in ((".csv", ","),) + (((".txt", "\t"),) if txt else ()):
        with open(OUT / f"{name}{ext}", "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f, delimiter=delim)
            w.writerow(header)
            for r in rows:
                w.writerow(["" if v is None else v for v in r])
    print(f"  wrote {name} ({len(rows)} rows)")


def deciles(items, key, low_first):
    """Split into ten groups of (near) equal council count by key; group 1 = lowest key if low_first else highest."""
    s = sorted(items, key=key, reverse=not low_first)
    n = len(s)
    for i, a in enumerate(s):
        a["_d"] = i * 10 // n + 1
    return s


def agg(group, hub_out=False):
    g = [a for a in group if not (hub_out and a["hub"])]
    c, b = sum(a["cars"] for a in g), sum(a["bev"] for a in g)
    c0, b0 = sum(a["cars0"] for a in g), sum(a["bev0"] for a in g)
    return {"n": len(g), "share": b / c * 100, "share0": b0 / c0 * 100, "growth": st.median(a["growth"] for a in g),   # median council: one fleet move cannot swing a group
            "cars": c, "bev": b, "hubs": sum(a["hub"] for a in group)}


def pearson(xs, ys):
    mx, my = st.mean(xs), st.mean(ys)
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    return sxy / math.sqrt(sum((x - mx) ** 2 for x in xs) * sum((y - my) ** 2 for y in ys))


def spearman(xs, ys):
    rk = lambda v: {i: r for r, i in enumerate(sorted(range(len(v)), key=lambda k: v[k]))}
    rx, ry = rk(xs), rk(ys)
    return pearson([rx[i] for i in range(len(xs))], [ry[i] for i in range(len(ys))])


def main():
    sv = per_car()
    cars = load_dft("veh0105.ods", "VEH0105", "Total", 1000)
    bevs = load_dft("veh0142.ods", "VEH0142", "Battery electric", 1)
    imd, gdhi = load_imd(), load_gdhi()

    A = []
    for code, c in cars.items():
        if code[0] not in "EWS" or code not in bevs:
            continue
        b = bevs[code]
        tc, pc, tb = c[("Total", NOW)], c[("Private", NOW)], b[("Total", NOW)]
        if tc < MIN_CARS:
            continue
        a = {"code": code, "name": c["name"], "country": {"E": "England", "W": "Wales", "S": "Scotland"}[code[0]],
             "cars": tc, "bev": tb, "cars0": c[("Total", YEAR_AGO)], "bev0": b[("Total", YEAR_AGO)],
             "company_share": (tc - pc) / tc, "gdhi": gdhi.get(code),
             "company_share0": (c[("Total", YEAR_AGO)] - c[("Private", YEAR_AGO)]) / c[("Total", YEAR_AGO)]}
        a["share"] = tb / tc * 100
        a["growth"] = (a["share"] / (a["bev0"] / a["cars0"] * 100) - 1) * 100
        a["hub"] = max(a["company_share"], a["company_share0"]) > HUB   # fleet hub now or a year ago (fleets move address)
        a["still"] = (tc - tb) * sv / 1e6
        if code[0] == "E":
            if code not in imd:
                stop(f"{code} {a['name']} has cars but no IoD 2025 row (boundary mismatch?)")
            a.update(imd[code])
        A.append(a)
    eng = [a for a in A if a["country"] == "England"]
    missing_imd = sorted(set(imd) - {a["code"] for a in eng})
    nog = [a["name"] for a in A if a["gdhi"] is None]
    if nog:
        stop(f"no GDHI 2024 for {nog}")
    hubs = sorted((a for a in A if a["hub"]), key=lambda a: -a["company_share"])
    print(f"  {len(A)} GB councils with {MIN_CARS:,}+ cars ({len(eng)} in England; IoD councils left out as too small: {missing_imd})")
    print(f"  fleet hubs (company cars > {HUB:.0%} of registered cars now or a year ago): {len(hubs)}: " +
          ", ".join(f"{a['name']} {a['company_share']:.0%}" for a in hubs))

    # --- England by IMD tenth (1 = most deprived: highest average score)
    deciles(eng, lambda a: a["imd_score"], low_first=False)
    d_rows, D = [], {}
    for d in range(1, 11):
        g = [a for a in eng if a["_d"] == d]
        x, y = agg(g), agg(g, hub_out=True)
        D[d] = (x, y)
        lab = {1: "1 (most deprived)", 10: "10 (least deprived)"}.get(d, str(d))
        d_rows.append([lab, round(x["share"], 2), round(y["share"], 2), round(x["growth"], 1), round(y["growth"], 1), x["n"], x["hubs"],
                       round(sum(a["still"] for a in g), 1), "; ".join(a["name"] for a in sorted(g, key=lambda a: -a["cars"])[:4])])
    write("FL_DEP1_BEV_by_IMD_decile", ["Deprivation tenth (England)", "BEV share of all cars (%)", "BEV share without fleet hubs (%)",
                                        "Median council growth in a year (%)", "Median growth without fleet hubs (%)", "Councils", "Fleet hubs",
                                        "Still to save a year if every car switched (£m)", "Largest councils"], d_rows)

    # --- GB by income tenth (1 = lowest income per head)
    deciles(A, lambda a: a["gdhi"], low_first=True)
    i_rows, I = [], {}
    for d in range(1, 11):
        g = [a for a in A if a["_d"] == d]
        x, y = agg(g), agg(g, hub_out=True)
        I[d] = (x, y)
        lab = {1: "1 (lowest income)", 10: "10 (highest income)"}.get(d, str(d))
        lo, hi = min(a["gdhi"] for a in g), max(a["gdhi"] for a in g)
        i_rows.append([lab, round(x["share"], 2), round(y["share"], 2), round(x["growth"], 1), round(y["growth"], 1), x["n"], x["hubs"],
                       f"£{lo:,.0f} to £{hi:,.0f}", round(sum(a["still"] for a in g), 1)])
    write("FL_DEP3_BEV_by_income_decile", ["Income tenth (Great Britain)", "BEV share of all cars (%)", "BEV share without fleet hubs (%)",
                                           "Median council growth in a year (%)", "Median growth without fleet hubs (%)", "Councils", "Fleet hubs",
                                           "Household income per head, 2024", "Still to save a year if every car switched (£m)"], i_rows)

    # --- scatters
    grp = lambda a: "Wigan and Sheffield" if a["name"] in SPOT else ("Fleet hub" if a["hub"] else "Other councils")
    order = {"Other councils": 0, "Fleet hub": 1, "Wigan and Sheffield": 2}
    sc = sorted(eng, key=lambda a: order[grp(a)])
    write("FL_DEP2_IMD_scatter", ["Council", "Group", "IMD 2025 average score (higher = more deprived)", "BEV share of all cars (%)",
                                  "Deprivation rank (1 = most deprived of 296)", "Growth in a year (%)", "Cars", "Company cars (% of cars)"],
          [[SPOT.get(a["name"], a["name"]), grp(a), round(a["imd_score"], 2), round(a["share"], 2), a["imd_rank"], round(a["growth"], 1),
            round(a["cars"]), round(a["company_share"] * 100, 1)] for a in sc])
    sc = sorted(A, key=lambda a: order[grp(a)])
    write("FL_DEP4_income_scatter", ["Council", "Group", "Household income per head 2024 (£)", "BEV share of all cars (%)", "Country",
                                     "Growth in a year (%)", "Cars", "Company cars (% of cars)"],
          [[SPOT.get(a["name"], a["name"]), grp(a), round(a["gdhi"]), round(a["share"], 2), a["country"], round(a["growth"], 1),
            round(a["cars"]), round(a["company_share"] * 100, 1)] for a in sc])

    # --- reference table
    write("LA_Deprivation_BEV_all_councils", ["ONS code", "Council", "Country", "Cars (all, registered)", "BEVs", "BEV share (%)",
                                              "BEV share a year earlier (%)", "Growth in a year (%)", "Company cars (% of cars)", "Fleet hub",
                                              "IMD 2025 average score", "IMD 2025 rank (1 = most deprived)", "Share of neighbourhoods in most deprived 10%",
                                              "Household income per head 2024 (£)", "Still to save a year if every car switched (£m, 7,000 miles)"],
          [[a["code"], a["name"], a["country"], round(a["cars"]), round(a["bev"]), round(a["share"], 3), round(a["bev0"] / a["cars0"] * 100, 3),
            round(a["growth"], 2), round(a["company_share"] * 100, 2), "Yes" if a["hub"] else "", a.get("imd_score"), a.get("imd_rank"),
            a.get("imd_10pct"), round(a["gdhi"]), round(a["still"], 2)] for a in sorted(A, key=lambda a: a["code"])], txt=False)

    # --- checks
    uk_c, uk_b = cars["K02000001"][("Total", NOW)], bevs["K02000001"][("Total", NOW)]
    assert abs(uk_b / uk_c - 0.0578) < 0.0005, uk_b / uk_c
    w = next(a for a in A if a["name"] == "Wigan")
    assert w["cars"] == 165605 and w["bev"] == 6153, (w["cars"], w["bev"])
    wm = next(a for a in A if a["name"] == "Westminster")
    assert abs(wm["share"] - 57.9) < 0.1
    assert sum(D[d][0]["n"] for d in D) == len(eng) and sum(I[d][0]["n"] for d in I) == len(A)
    assert abs(sum(a["bev"] for a in A) - sum(D[d][0]["bev"] for d in D) - sum(a["bev"] for a in A if a["country"] != "England")) < 1e-6

    # --- findings
    xs_e = [a["imd_score"] for a in eng]
    print("\n  ENGLAND, by deprivation tenth (share all cars / without fleet hubs / growth a year / growth w/o hubs):")
    for d in range(1, 11):
        x, y = D[d]
        print(f"    {d:>2}: {x['share']:5.2f}%  {y['share']:5.2f}%  {x['growth']:+.0f}%  {y['growth']:+.0f}%  ({x['n']} councils, {x['hubs']} hubs)")
    nh = [a for a in eng if not a["hub"]]
    print(f"  correlation IMD score vs BEV share: all {spearman(xs_e, [a['share'] for a in eng]):+.2f} (Spearman), "
          f"without hubs {spearman([a['imd_score'] for a in nh], [a['share'] for a in nh]):+.2f}; vs growth without hubs "
          f"{spearman([a['imd_score'] for a in nh], [a['growth'] for a in nh]):+.2f}")
    print("\n  GREAT BRITAIN, by income tenth:")
    for d in range(1, 11):
        x, y = I[d]
        print(f"    {d:>2}: {x['share']:5.2f}%  {y['share']:5.2f}%  {x['growth']:+.0f}%  {y['growth']:+.0f}%  ({x['n']} councils, {x['hubs']} hubs)")
    nh = [a for a in A if not a["hub"]]
    print(f"  correlation income vs BEV share: all {spearman([a['gdhi'] for a in A], [a['share'] for a in A]):+.2f}, without hubs "
          f"{spearman([a['gdhi'] for a in nh], [a['share'] for a in nh]):+.2f}; vs growth without hubs "
          f"{spearman([a['gdhi'] for a in nh], [a['growth'] for a in nh]):+.2f}")
    for n in ("Wigan", "Sheffield"):
        a = next(z for z in A if z["name"] == n)
        print(f"  {n}: {a['share']:.2f}% BEV, +{a['growth']:.0f}%, IMD rank {a.get('imd_rank')} of 296, income £{a['gdhi']:,.0f}, "
              f"company cars {a['company_share']:.0%}")
    print("  checks ok")


if __name__ == "__main__":
    main()
