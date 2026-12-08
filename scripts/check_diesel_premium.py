"""Independent check of UK_Diesel_Premium.xlsx.

Re-derives the headline figures from the raw files in data/diesel_premium/ with a
day-level method (no spreadsheet formulas involved), then compares them with the
workbook's cached results. openpyxl strips cached values, so open the workbook in
Excel and save once after a rebuild before running this.

    python scripts/check_diesel_premium.py [--end YYYY-MM-DD]
"""
import datetime as dt
import os
import sys

import pandas as pd
from openpyxl import load_workbook

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_diesel_premium as B  # loaders and constants only; build() is not run

sys.stdout.reconfigure(encoding="utf-8")
TOL = 1e-6
fails = 0


def check(label, ok, detail=""):
    global fails
    print(f"  [{'ok' if ok else 'FAIL'}] {label}{'  ' + detail if detail else ''}")
    fails += 0 if ok else 1


def main():
    wb = load_workbook(B.OUT, data_only=True)
    ws_p = wb["Params"]
    end = ws_p["C8"].value
    if end is None:
        sys.exit("Workbook has no cached values: open it in Excel, save, and rerun.")
    end = end.date() if isinstance(end, dt.datetime) else end
    if "--end" in sys.argv:
        end = dt.date.fromisoformat(sys.argv[sys.argv.index("--end") + 1])
        print(f"  (recomputing for end w/c {end}; workbook comparisons skipped)")
    start = B.START

    prices = B.load_prices().set_index("Date")
    hmrc = B.load_hmrc()
    cpi = B.load_ons(B.F_CPI)

    # DUKES road share, read directly (not via the build's loader)
    x = pd.ExcelFile(os.path.join(B.DATA, B.F_DUKES))
    yr = str(max(int(n) for n in x.sheet_names if n.isdigit()))
    dk = x.parse(yr, header=None).set_index(0)
    dk.index = dk.index.astype(str).str.strip()
    hdr = [str(c).split("\n")[0] for c in dk.iloc[3].tolist()]  # header row
    wd, pt = hdr.index("White diesel"), hdr.index("Petrol")
    share = {0: dk.loc["Road"].iloc[wd] / dk.loc["Total demand"].iloc[wd],
             1: dk.loc["Road"].iloc[pt] / dk.loc["Total demand"].iloc[pt]}

    print("Source checks")
    win = prices.loc[(prices.index >= dt.date(2025, 3, 1))]
    check("duty 52.95p and VAT 20% in every week since Mar 2025",
          (win[["ULSP_duty", "ULSD_duty"]] == 52.95).all().all() and (win[["ULSP_vat", "ULSD_vat"]] == 20).all().all())
    ann = sum(v[0] for m, v in hmrc.items() if m.year == 2025)
    check("HMRC 2025 diesel within 25-28bn litres", 25_000 <= ann <= 28_000, f"{ann:,.0f} ML")

    check(f"DUKES {yr} road share of diesel between 80% and 95%", 0.80 <= share[0] <= 0.95, f"{share[0]:.4%}")
    check(f"DUKES {yr} road share of petrol is 100%", abs(share[1] - 1) < 1e-9)

    # gap-fill: average YoY change over war months with HMRC data, applied to 2025 months
    war = [m for m in hmrc if m >= dt.date(start.year, start.month, 1)]
    ratio = {k: sum(hmrc[m][k] for m in war) / sum(hmrc[dt.date(m.year - 1, m.month, 1)][k] for m in war)
             for k in (0, 1)}
    print(f"  gap-fill ratios ({min(war):%b}-{max(war):%b %Y}): diesel {ratio[0] - 1:+.2%}, "
          f"petrol {ratio[1] - 1:+.2%}")

    def used(month, k):  # all uses, ML
        if month in hmrc:
            return hmrc[month][k]
        return used(dt.date(month.year - 1, month.month, 1), k) * ratio[k]

    def daily(day, k):  # road only
        m = dt.date(day.year, day.month, 1)
        nd = (dt.date(m.year + (m.month == 12), m.month % 12 + 1, 1) - m).days
        return used(m, k) * share[k] / nd

    def cpi_ratio(day):
        m = dt.date(day.year, day.month, 1)
        if m not in cpi:
            m = max(cpi)
        return cpi[m] / cpi[dt.date(m.year - 1, m.month, 1)]

    def ex_tax(p, fuel):
        return p[f"{fuel}_pump"] / (1 + p[f"{fuel}_vat"] / 100) - p[f"{fuel}_duty"]

    weeks = []
    w = start
    while w <= end:
        weeks.append(w)
        w += dt.timedelta(days=7)

    tot = {"diesel": 0.0, "petrol": 0.0}
    est_diesel = 0.0
    last_measured_day = max(hmrc)
    last_measured_day = dt.date(last_measured_day.year + (last_measured_day.month == 12),
                                last_measured_day.month % 12 + 1, 1) - dt.timedelta(days=1)
    for w in weeks:
        b = w - dt.timedelta(days=B.BASELINE_OFFSET)
        r = cpi_ratio(w)
        for k, fuel, key in [(0, "ULSD", "diesel"), (1, "ULSP", "petrol")]:
            v26 = sum(daily(w + dt.timedelta(days=i), k) for i in range(7))
            v25 = sum(daily(b + dt.timedelta(days=i), k) for i in range(7))
            prem = (v26 * ex_tax(prices.loc[w], fuel) - v25 * ex_tax(prices.loc[b], fuel) * r) / 100
            tot[key] += prem
            if key == "diesel" and w + dt.timedelta(days=6) > last_measured_day:
                est_diesel += prem
    days = len(weeks) * 7
    print(f"\nIndependent result, w/c {start} - w/c {end} ({len(weeks)} weeks)")
    print(f"  diesel £{tot['diesel']:,.1f}m  (£{tot['diesel'] / days:,.2f}m/day), "
          f"of which on estimated volumes £{est_diesel:,.1f}m ({est_diesel / tot['diesel']:.1%})")
    print(f"  petrol £{tot['petrol']:,.1f}m  (£{tot['petrol'] / days:,.2f}m/day)")

    # per fill
    lp = end  # per-fill week = window end (Params C8)
    lb = lp - dt.timedelta(days=B.BASELINE_OFFSET)
    fill = 50 * (prices.loc[lp, "ULSD_pump"] - prices.loc[lb, "ULSD_pump"] * cpi_ratio(lp)) / 100
    print(f"  per 50 L fill, w/c {lp}: £{fill:,.2f}")

    # van
    van_km = 58.8 / 4.88 * 1000 * 1.609344
    l_km = 0.25716 / 2.58354
    ofgem = [(dt.date(2026, 1, 1), 27.69), (dt.date(2026, 4, 1), 24.67), (dt.date(2026, 7, 1), 26.11)]
    km_wk = van_km * 7 / 365
    extra = dsl = ev = 0.0
    for w in weeks:
        b = w - dt.timedelta(days=B.BASELINE_OFFSET)
        p26 = prices.loc[w, "ULSD_pump"] / 1.2
        p25 = prices.loc[b, "ULSD_pump"] / 1.2
        e = [rate for s, rate in ofgem if s <= w][-1] / 1.05
        extra += km_wk * l_km * (p26 - p25 * cpi_ratio(w)) / 100
        dsl += km_wk * l_km * p26 / 100
        ev += km_wk * 0.32519 * e / 100
    print(f"  van: extra diesel £{extra:,.0f}, diesel £{dsl:,.0f} vs eVan £{ev:,.0f} -> saving £{dsl - ev:,.0f}")

    # average diesel car on T&E's assumptions, pump prices incl. tax
    car = sum((prices.loc[w, "ULSD_pump"] - prices.loc[w - dt.timedelta(days=B.BASELINE_OFFSET), "ULSD_pump"]
               * cpi_ratio(w)) for w in weeks) / 100 * 6.91 / 100 * 10000 * 7 / 365
    print(f"  average diesel car (T&E assumptions): £{car:,.2f}")

    if "--end" in sys.argv:
        return
    print("\nWorkbook vs independent")
    we, wq = wb["Calc_Economy"], wb["Calc_PerVehicle"]
    pairs = [("diesel total £m", we["B10"].value, tot["diesel"]),
             ("diesel £m/day", we["E10"].value, tot["diesel"] / days),
             ("petrol total £m", we["H10"].value, tot["petrol"]),
             ("diesel on estimated volumes £m", we["E15"].value, est_diesel),
             ("per fill £", wq["D13"].value, fill),
             ("van extra diesel £", wq["D18"].value, extra),
             ("eVan saving £", wq["D22"].value, dsl - ev),
             ("average diesel car £ (T&E assumptions)", wq["D31"].value, car)]
    for lab, got, want in pairs:
        ok = got is not None and abs(got - want) <= TOL * max(1, abs(want))
        check(lab, ok, f"workbook {got!r:.12} vs {want:.6f}" if got is not None else "no cached value")

    # parc cross-check, recomputed from the VEH9901 aggregate
    agg = pd.read_csv(os.path.join(B.DATA, B.F_PARC_AGG))
    mids = {"B: 1 to 50": 25, "C: 51 to 75": 63, "D: 76 to 90": 83, "E: 91 to 100": 95.5,
            "F: 101 to 110": 105.5, "G: 111 to 130": 120.5, "H: 131 to 150": 140.5, "I: 151 to 170": 160.5,
            "J: 171 to 190": 180.5, "K: 191 to 225": 208, "L: 226 to 255": 240.5, "M: 256+": 280}
    ups = {2007: .1565, 2008: .1830, 2009: .2095, 2010: .2360, 2011: .2625, 2012: .2763, 2013: .2900,
           2014: .3333, 2015: .4150, 2016: .3800, 2017: .3150, 2018: .3150, 2019: .3150, 2020: .2225,
           2021: .2248, 2022: .2275, 2023: .2295, 2024: .2299, 2025: .2301, 2026: .2301}

    def band_avg(s):
        b = s[s.CO2_Band.isin(mids)]
        return (b.Number * b.CO2_Band.map(mids)).sum() / b.Number.sum()

    def parc_ml(body, km, uplift):
        s = agg[agg.BodyType == body]
        tot = 0.0
        for y, g in s.groupby("YearFirstReg"):
            avg = band_avg(s[s.YearFirstReg == 2012]) if body != "Cars" and y < 2012 else band_avg(g)
            tot += g.Number.sum() * avg / 26.282 * (1 + uplift(y)) / 100 * km / 1e6
        return tot

    n_van = agg[agg.BodyType == "Light goods vehicles"].Number.sum()
    car_ml = parc_ml("Cars", 8000 * 1.609344, lambda y: ups.get(y, .15))
    van_ml = parc_ml("Light goods vehicles", 58.8e9 * 0.9364 / n_van * 1.609344, lambda y: .15)
    wx = wb["Crosscheck_Parc"]
    for lab, got, want in [("parc cars ML/yr", wx["C8"].value, car_ml), ("parc vans ML/yr", wx["C9"].value, van_ml)]:
        check(lab, got is not None and abs(got - want) <= TOL * want, f"workbook {got!r:.10} vs {want:.4f}")

    # weekly volumes sum back to months (full months inside the table)
    wv = wb["Volumes"]
    vol_used = {}
    for row in wv.iter_rows(min_row=3, values_only=True):
        if isinstance(row[0], dt.datetime):
            vol_used[row[0].date()] = row[4]
    for m in [dt.date(2026, 3, 1), dt.date(2026, 6, 1), dt.date(2026, 8, 1)]:
        check(f"Volumes sheet diesel, all uses, {m:%b %Y}", abs(vol_used[m] - used(m, 0)) < 1e-6,
              f"{vol_used[m]:,.3f} vs {used(m, 0):,.3f}")
    print(f"\n{'ALL CHECKS PASSED' if not fails else f'{fails} CHECK(S) FAILED'}")
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
