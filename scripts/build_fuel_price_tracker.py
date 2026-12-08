"""Build the UK fuel price tracker: diesel and petrol pump prices, and what the
2026 oil shock has cost UK road users since 2 Mar 2026.

STANDALONE. DESNZ / HMRC / DUKES / ONS CPI / DfT / DESNZ GHG factors only. Never
mix with Dataforce or New AutoMotive figures. Same method as
fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx (see fuel_prices/diesel_premium/UK_Diesel_Premium_NOTES.md), redone in
the standard library because pandas is blocked on this machine, so the old
build_diesel_premium.py can no longer run. scripts/check_fuel_price_tracker.py
proves the two give the same answers on the workbook's own inputs.

    uv run --with openpyxl python scripts/build_fuel_price_tracker.py           # rebuild from local files
    uv run --with openpyxl python scripts/build_fuel_price_tracker.py --fetch   # fetch the latest sources first

--fetch downloads, without asking (it runs unattended every Tuesday):
  * DESNZ weekly road fuel prices CSV (2018 on) - every run; new weeks each Tuesday
  * ONS CPI D7BT CSV - every run; new month mid-month
  * HMRC Hydrocarbon Oils Bulletin tables (.ods) - only when a new file appears
    on gov.uk (six-monthly; Jul-Dec 2026 expected about end of January 2027)
Each file is checked before it replaces the local copy; a bad or failed download
keeps the old file and is reported in status.json.

Writes
  dashboards/fuel_price_tracker/UK_Fuel_Price_Tracker.html   one file, opens in any browser
  dashboards/fuel_price_tracker/artifact/UK_Fuel_Price_Tracker.html   Claude artifact copy
  dashboards/fuel_price_tracker/netlify/bundle/  fixed inputs + latest data + template for the
      Netlify scheduled function (the private Netlify copy updates itself from DESNZ each Tuesday)
  data/fuel_price_tracker/tracker_results.json   every figure on the page (read by the check)
  data/fuel_price_tracker/status.json            this run: what was fetched, what changed, warnings
  data/fuel_price_tracker/update_log.csv         one row per build
"""
import csv
import datetime as dt
import io
import json
import os
import shutil
import sys
import tempfile
import urllib.request
import xml.etree.ElementTree as ET
from decimal import ROUND_HALF_UP, Decimal


def pounds(x):
    """Round to the penny, half up (as Excel ROUND and netlify/lib/core.mjs r2): 50 L x 198.19p = 99.095 -> 99.10.
    Python's round() would give 99.09 (it rounds the float 99.09499...); the 9-dp step removes that float noise."""
    return float(Decimal(repr(round(x, 9))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
import zipfile
from pathlib import Path

import openpyxl

sys.stdout.reconfigure(encoding="utf-8")

ROOT = Path(__file__).resolve().parent.parent
DATA = ROOT / "data" / "fuel_price_tracker"          # files this tracker fetches
STATIC = ROOT / "data" / "diesel_premium"            # fixed inputs shared with the workbook
TEMPLATE = ROOT / "scripts" / "fuel_price_tracker_template.html"   # story design since 2026-11-11 (old: scripts/_superseded/)
# Hand-kept inputs of the story design (moved from build_tracker_slim_mockup.py, 2026-11-11). Launched "as is" by the
# user on 2026-11-11 with these STILL TO BE CHECKED: tank sizes (from memory), shop prices other than the pint, food
# shop and TV licence, and the 10p overnight rate.
# Release 1 (2026-11-11, after the team's review): the checkout and 'Your car' are off the page (parked in
# scripts/_parked/), so "tanks", "shop", "shop_source" and "buys" are NOT read by the page for now. Left here for
# their return; the checkout is to be rebuilt on ONS household spending.
STORY_EXTRA = {
    # fuel tank sizes, litres, typical for each segment's example models (from memory: RE-CHECK against spec pages)
    "tanks": {"Mini": 36, "Supermini": 44, "Lower medium": 50, "Upper medium": 66, "Executive": 59,
              "Luxury": 76, "Sports": 45, "Dual purpose 4X4": 55, "MPV": 64},
    "public_url": "https://ukfuelpricetracker.netlify.app/",
    # BEV charging basis (changed 2026-11-24 at the user's request; was 80% at home at 10p, 4 miles per kWh):
    # 7,000 miles a year; 80% of charging at home, of which 50% (ASSUMPTION, no reliable source) on an overnight EV tariff
    # at 6.5p per kWh (advertised rates 6.5-9.5p, NOT checked on supplier pages) and 50% at the Ofgem cap; 20% public at the
    # tracker's slow/fast price. One consumption (DESNZ kWh per km) for all charging.
    "bev_basis": {"home_share": 0.8, "tariff_share": 0.5, "tariff_rate": 6.5},
    # "What does £X of fuel buy?" (2026-11-11): the average commuting trip by car driver in England, DfT National Travel
    # Survey 2025, table NTS0409 (data/commute/nts0409.ods, updated 10 Sep 2026): 658 miles over 62 commuting trips per
    # person a year as a car or van driver = 10.6 miles a trip. A month of commuting = 2 trips x 20 working days (assumed).
    "commute": {"trip_miles": 658 / 62, "nts_miles": 658, "nts_trips": 62, "days_per_month": 20,
                "source": "DfT National Travel Survey 2025, table NTS0409: 658 miles over 62 commuting trips a year as a car or van driver",
                "url": "https://www.gov.uk/government/statistical-data-sets/nts04-purpose-of-trips"},
    # checkout shelf: [name, price in GBP ("tank" = 50 L of petrol this week), icon]. Sourced: pint (ONS, Jan 2025),
    # food (Defra Family Food, year to March 2025), TV licence (DCMS 2026/27). Others typical prices: CHECK.
    "shop": [["A pint of lager", 4.83, "pint"], ["A Freddo", 0.30, "choc"], ["A takeaway coffee", 3.50, "coffee"],
             ["Fish and chips", 10.00, "chips"], ["A weekend away", 250.00, "case"], ["A sausage roll", 1.35, "roll"],
             ["A week of food shopping", 33.63, "shop"], ["A cinema ticket", 8.50, "cinema"], ["A festival ticket", 280.00, "gig"],
             ["A meal deal", 3.85, "deal"], ["New trainers", 60.00, "shoe"], ["A month of streaming", 12.99, "stream"],
             ["A year's TV licence", 180.00, "tv"], ["A full tank of petrol", "tank", "pump"]],
    "shop_source": "ONS, Defra, DCMS and typical shop prices; to be checked",
    "buys": {"food_pp_week": 33.63, "food_source": "Defra Family Food, year to March 2025: food and drink bought for the home, per person per week",
             "tv_licence": 180.0, "tv_source": "colour TV licence 2026/27 (DCMS)"},
}
OUT = ROOT / "dashboards" / "fuel_price_tracker"
NETLIFY = OUT / "netlify"                            # Netlify functions project (private copy)

F_PRICES = DATA / "weekly_road_fuel_prices.csv"
F_PRICES_PREV = DATA / "weekly_road_fuel_prices_previous.csv"
F_CPI = DATA / "ons_cpi_d7bt.csv"
F_DUKES = STATIC / "DUKES_3.2.xlsx"
F_GHG = STATIC / "ghg-conversion-factors-2026-flat-format-revised.xlsx"
F_RESULTS = DATA / "tracker_results.json"
F_STATUS = DATA / "status.json"
F_LOG = DATA / "update_log.csv"
F_FETCHLOG = DATA / "fetch_log.json"

START = dt.date(2026, 3, 2)          # T&E: first Monday after the strikes on Iran
PRE_CRISIS_WEEK = dt.date(2026, 2, 23)
PRICE_HISTORY_FROM = dt.date(2024, 1, 1)

# ---------------------------------------------------------------- parameters (all stated on the page)
TANK_EXAMPLES = [  # (label, litres, fuel(s), example) - tank sizes as FL_Diesel_Per_Fill
    ("Small car", 41, ("diesel", "petrol"), "Vauxhall Corsa"),
    ("Medium car", 50, ("diesel", "petrol"), "T&E's standard 50-litre fill"),
    ("Large SUV", 80, ("diesel", "petrol"), "BMW X5"),
    ("Small van", 50, ("diesel",), "Citroën Berlingo"),
    ("Medium van", 55, ("diesel",), "Ford Transit Custom"),
    ("Large van", 70, ("diesel",), "Ford Transit"),
]
CAR_KM = 10_000                      # T&E's EU assumption; the workbook's headline car column
VAN_MILES_BN, VAN_STOCK_M = 58.8, 4.88  # DfT road traffic 2025 (GB) / VEH1103a licensed LGVs (UK)
VAN_KM = VAN_MILES_BN / VAN_STOCK_M * 1000 * 1.609344
# DESNZ GHG 2026 (level 2, level 3, page label, size note, how common, fuel)
SIZES = [
    ("Cars (by size)", "Small car", "Small car", "engine under 1.4 L", "", "petrol"),
    ("Cars (by size)", "Medium car", "Medium car", "engine 1.4 to 2.0 L", "", "petrol"),
    ("Cars (by size)", "Large car", "Large car", "engine over 2.0 L", "", "petrol"),
    ("Cars (by size)", "Average car", "Average petrol car", "all petrol cars", "", "petrol"),
    ("Cars (by size)", "Small car", "Small car", "engine under 1.7 L", "39% of diesel cars registered 2008-25", "diesel"),
    ("Cars (by size)", "Medium car", "Medium car", "engine 1.7 to 2.0 L", "41% of diesel cars registered 2008-25", "diesel"),
    ("Cars (by size)", "Large car", "Large car", "engine over 2.0 L", "20% of diesel cars registered 2008-25", "diesel"),
    ("Cars (by size)", "Average car", "Average diesel car", "all diesel cars", "", "diesel"),
    ("Vans", "Class I (up to 1.305 tonnes)", "Small van", "Class I, up to 1.305 t", "2% of diesel van mileage", "diesel"),
    ("Vans", "Class II (1.305 to 1.74 tonnes)", "Medium van", "Class II, 1.305 to 1.74 t", "24% of diesel van mileage", "diesel"),
    ("Vans", "Class III (1.74 to 3.5 tonnes)", "Large van", "Class III, 1.74 to 3.5 t", "74% of diesel van mileage", "diesel"),
    ("Vans", "Average (up to 3.5 tonnes)", "Average diesel van", "all diesel vans up to 3.5 t", "", "diesel"),
]
# Types of car: DESNZ GHG 2026 "Cars (by market segment)" (SMMT segments). Every segment has petrol, diesel
# and BEV factors. (DESNZ segment, page label, example models - illustrative only, icon key for the page)
SEGMENTS = [
    ("Mini", "City car", "Hyundai i10, Kia Picanto", "city"),
    ("Supermini", "Small hatchback", "Vauxhall Corsa, Ford Fiesta", "hatch"),
    ("Lower medium", "Family hatchback", "VW Golf, Ford Focus", "hatch"),
    ("Upper medium", "Large family car", "Skoda Superb, VW Passat", "saloon"),
    ("Executive", "Executive car", "BMW 3 Series, Audi A4", "saloon"),
    ("Luxury", "Luxury car", "Mercedes S-Class, Range Rover", "saloon"),
    ("Sports", "Sports car", "Mazda MX-5, Porsche 911", "sports"),
    ("Dual purpose 4X4", "SUV or 4x4", "Nissan Qashqai, Kia Sportage", "suv"),
    ("MPV", "People carrier", "Ford S-Max, VW Touran", "mpv"),
]
SEG_L2 = "Cars (by market segment)"

# DESNZ ECUK 2025 Table C8, white diesel, 2023, Mt (applied uniformly, as T&E did)
ECUK_SPLIT = [("Cars", 8.455), ("Vans (LGVs)", 5.486), ("HGVs", 3.659 + 1.922), ("Buses and coaches", 0.697)]

# ---------------------------------------------------------------- HAND-KEPT inputs (no feed to fetch; update by hand)
# Ofgem price cap: GB average electricity unit rate, Direct Debit, default tariff, as households pay it.
# Ofgem announces each quarter about 5 weeks ahead (next: 1 Jan 2027, due late Nov 2026). If a quarter
# starts without a row here, the build keeps the last rate and warns (status.json, Netlify status).
# (period start, p/kWh as paid, VAT % included, source page). Every rate checked on ofgem.gov.uk 2026-11-04.
_OFG = "https://www.ofgem.gov.uk/news/changes-energy-price-cap-between-"
OFGEM_CAPS = [
    ("2025-01-01", 24.86, 5, _OFG + "1-january-and-31-march-2025"),
    ("2025-04-01", 27.03, 5, _OFG + "1-april-and-30-june-2025"),
    ("2025-07-01", 25.73, 5, _OFG + "1-july-and-30-september-2025"),
    ("2025-10-01", 26.35, 5, _OFG + "1-october-and-31-december-2025"),
    ("2026-01-01", 27.69, 5, _OFG + "1-january-and-31-march-2026"),
    ("2026-04-01", 24.67, 5, _OFG + "1-april-and-30-june-2026"),
    ("2026-07-01", 26.11, 5, _OFG + "1-july-and-30-september-2026"),
    ("2026-10-01", 26.32, 0, _OFG + "1-october-and-31-december-2026"),  # VAT removed from electricity 1 Oct 2026 - 31 Mar 2027
]
# Zapmap Charging Price Index, weighted average pay-as-you-go price (monthly; one reading, not a series).
PUBLIC_CHARGING = {"month": "2026-09-01", "slow_fast": 54.0, "rapid": 79.0, "published": "2026-10-07",
                   "source": "Zapmap Charging Price Index", "url": "https://www.zapmap.com/ev-stats/charging-price-index"}
# ONS: UK population, mid-2025 (provisional estimate, released 27 Nov 2025).
POPULATION = {"value": 69_487_000, "label": "mid-2025, provisional",
              "source": "ONS, Provisional population estimate for the UK: mid-2025",
              "url": "https://www.ons.gov.uk/peoplepopulationandcommunity/populationandmigration/populationestimates/bulletins/provisionalpopulationestimatefortheuk/mid2025"}
RUNNING_FROM = "2025-01-06"          # cost-per-mile series starts with the first verified Ofgem cap
KM_PER_MILE = 1.609344

UA = {"User-Agent": "Mozilla/5.0 (T&E analysis)"}
GOVUK_API = "https://www.gov.uk/api/content/government/statistics/"
ONS_CPI_URL = "https://www.ons.gov.uk/generator?format=csv&uri=/economy/inflationandpriceindices/timeseries/d7bt/mm23"
MAX_BYTES = 20 * 1024 * 1024

PRICE_COLS = ["Date", "ULSP (Ultra low sulphur unleaded petrol) Pump price in pence/litre",
              "ULSD (Ultra low sulphur diesel) Pump price in pence/litre",
              "ULSP (Ultra low sulphur unleaded petrol) Duty rate in pence/litre",
              "ULSD (Ultra low sulphur diesel) Duty rate in pence/litre",
              "ULSP (Ultra low sulphur unleaded petrol) VAT percentage rate",
              "ULSD (Ultra low sulphur diesel) VAT percentage rate"]


def stop(msg):
    sys.exit("STOP: " + msg)


# ================================================================ loaders
def parse_prices(text):
    """DESNZ weekly CSV -> {monday: {'petrol': (pump, duty, vat), 'diesel': (...)}}."""
    rows = list(csv.reader(io.StringIO(text.lstrip("﻿"))))
    if [c.strip() for c in rows[0]] != PRICE_COLS:
        raise ValueError(f"DESNZ CSV header changed: {rows[0]}")
    out = {}
    for r in rows[1:]:
        if not r or not r[0].strip():
            continue
        d, m, y = (int(x) for x in r[0].split("/"))
        day = dt.date(y, m, d)
        v = [float(x) for x in r[1:7]]
        out[day] = {"petrol": (v[0], v[2], v[4]), "diesel": (v[1], v[3], v[5])}
    days = sorted(out)
    if any(d.weekday() != 0 for d in days):
        raise ValueError("DESNZ CSV has a non-Monday date")
    if any((b - a).days != 7 for a, b in zip(days, days[1:])):
        raise ValueError("DESNZ CSV has a missing or repeated week")
    for d in days:
        for f in ("petrol", "diesel"):
            pump, duty, vat = out[d][f]
            if not (80 <= pump <= 350 and 40 <= duty <= 80 and vat in (5, 15, 17.5, 20)):
                raise ValueError(f"DESNZ CSV implausible {f} row {d}: {out[d][f]}")
    return out


def load_prices(path=F_PRICES):
    return parse_prices(Path(path).read_text(encoding="utf-8-sig"))


def parse_cpi(text):
    out, release = {}, "?"
    for line in text.lstrip("﻿").splitlines():
        parts = [x.strip().strip('"') for x in line.split('","')]
        if line.startswith('"Release date"'):
            release = line.split(",")[1].strip('"')
        if len(parts) != 2:
            continue
        try:
            m = dt.datetime.strptime(parts[0].title(), "%Y %b").date()
        except ValueError:
            continue
        out[m] = float(parts[1])
    if len(out) < 24 or max(out) < dt.date(2026, 1, 1):
        raise ValueError("ONS CPI file has too few months")
    return out, release


def load_cpi(path=F_CPI):
    return parse_cpi(Path(path).read_text(encoding="utf-8-sig"))


def _ods_rows(path, sheet):
    T = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
    O = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("content.xml"))
    for t in root.iter(T + "table"):
        if t.get(T + "name") != sheet:
            continue
        rows = []
        for r in t.iter(T + "table-row"):
            vals = []
            for c in r.findall(T + "table-cell") + r.findall(T + "covered-table-cell"):
                n = min(int(c.get(T + "number-columns-repeated", "1")), 60)
                v = c.get(O + "value")
                if v is None:
                    v = "".join(c.itertext()) or None
                vals.extend([v] * n)
            rows.append(vals)
        return rows
    raise ValueError(f"{path.name}: no sheet {sheet}")


def parse_hmrc(path):
    """HMRC Oils Bulletin Table 2c: fossil 'Diesel' and 'Unleaded petrol' clearances,
    million litres per calendar month. Biofuels left out, as T&E did."""
    rows = _ods_rows(Path(path), "Table_2_quantities")
    hdr = next(i for i, r in enumerate(rows) if r and str(r[0]).startswith("Table 2c"))
    cols = [str(c) for c in rows[hdr]]
    cd, cp = cols.index("Diesel (million litres)"), cols.index("Unleaded petrol (million litres)")
    out = {}
    for r in rows[hdr + 1:]:
        if not r or r[0] is None:
            continue
        if str(r[0]).startswith("Table "):
            break
        lab = str(r[0]).replace("[provisional]", "").strip()
        try:
            m = dt.datetime.strptime(lab, "%B %Y").date()
        except ValueError:
            continue
        out[m] = {"diesel": float(r[cd]), "petrol": float(r[cp])}
    if not out or dt.date(2025, 12, 1) not in out:
        raise ValueError(f"{Path(path).name}: Table 2c has no months to Dec 2025")
    return out


def hmrc_files():
    return sorted([p for d in (DATA, STATIC) if d.exists() for p in d.glob("Oils_Tab_*.ods")])


def load_hmrc():
    """The HMRC file that reaches the latest month (DATA first, then the workbook's copy)."""
    best = None
    for p in hmrc_files():
        try:
            v = parse_hmrc(p)
        except Exception as e:  # noqa: BLE001 - a bad file is skipped, not fatal
            print(f"  ! {p.name} unreadable ({e}); skipped")
            continue
        if best is None or max(v) > max(best[1]):
            best = (p, v)
    if best is None:
        stop("no readable HMRC Oils_Tab_*.ods")
    return best


def load_dukes(path=F_DUKES):
    """DUKES Table 3.2, latest year: road share of white (full-duty) diesel and of petrol."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    yr = max(int(n) for n in wb.sheetnames if n.isdigit())
    rows = [list(r) for r in wb[str(yr)].iter_rows(values_only=True)]
    cols = [str(c).split("\n")[0].strip() if c is not None else "" for c in rows[3]]
    cw, cp = cols.index("White diesel"), cols.index("Petrol")
    lab = {str(r[0]).strip(): r for r in rows if r and r[0] is not None}
    d = {"year": yr, "wd_road": float(lab["Road"][cw]), "wd_total": float(lab["Total demand"][cw]),
         "p_road": float(lab["Road"][cp]), "p_total": float(lab["Total demand"][cp])}
    d["share_diesel"] = d["wd_road"] / d["wd_total"]
    d["share_petrol"] = d["p_road"] / d["p_total"]
    return d


def load_ghg(path=F_GHG):
    per_km, per_litre = {}, {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for row in wb["Factors by Category"].iter_rows(values_only=True):
        scope, l1, l2, l3, _, col, uom, unit, val = row[1:10]
        if unit != "kg CO2e" or scope != "Scope 1":
            continue
        if l1 in ("Passenger vehicles", "Delivery vehicles") and col in ("Diesel", "Petrol") and uom == "km":
            per_km[(l2, l3, col.lower())] = float(val)
        if l1 == "Fuels" and uom == "litres" and l3 in ("Diesel (average biofuel blend)", "Petrol (average biofuel blend)"):
            per_litre[l3.split()[0].lower()] = float(val)
    return per_km, per_litre


def load_bev_kwh(path=F_GHG, segments=False):
    """DESNZ GHG 2026, SECR kWh UK electricity for EVs > Cars, BEV, kWh per km: the average car,
    or (segments=True) {DESNZ market segment: kWh/km}."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    out = {}
    for row in wb["Factors by Category"].iter_rows(values_only=True):
        scope, l1, l2, l3, _, col, uom, unit, val = row[1:10]
        if l1 == "SECR kWh UK electricity for EVs" and col == "Battery Electric Vehicle" and uom == "km":
            if not segments and l2 == "Cars (by size)" and l3 == "Average car":
                return float(val)
            if segments and l2 == SEG_L2:
                out[l3] = float(val)
    if segments and all(out.get(s[0]) for s in SEGMENTS):
        return out
    stop("DESNZ GHG file has no BEV car kWh/km for " + ("every segment" if segments else "the average car"))


def make_elec(bev_kwh_km, seg_kwh=None):
    """The hand-kept inputs, in the shape both compute() copies (Python and JS) read."""
    e = {"caps": [list(c) for c in OFGEM_CAPS], "public": dict(PUBLIC_CHARGING), "population": dict(POPULATION),
         "bev_kwh_km": bev_kwh_km, "from": RUNNING_FROM, "km_per_mile": KM_PER_MILE}
    if seg_kwh:
        e["seg_kwh"] = dict(seg_kwh)
    return e


def running_costs(prices, per_km, per_litre, totals, n_days, end, elec, segments=None):
    """Per person, the Ofgem electricity price, and pence per mile for an average petrol car,
    diesel car and BEV. Mirrored in netlify/lib/core.mjs (runningCosts)."""
    caps = sorted(elec["caps"])
    kpm = elec["km_per_mile"]

    def cap_on(day):  # the cap in force on that Monday (None before the first entered quarter)
        rows = [c for c in caps if c[0] <= day]
        return rows[-1] if rows else None

    l100 = {f: per_km[("Cars (by size)", "Average car", f)] / per_litre[f] * 100 for f in ("diesel", "petrol")}
    kwh = elec["bev_kwh_km"]

    def ppm_fuel(f, d):
        return l100[f] / 100 * kpm * prices[d][f][0]

    def elec_row(c):
        return {"start": c[0], "rate": c[1], "vat": c[2], "ex_vat": c[1] / (1 + c[2] / 100)}

    days = sorted(d.isoformat() for d in prices if elec["from"] <= d.isoformat() <= end.isoformat())
    dd = [dt.date.fromisoformat(s) for s in days]
    series = {"dates": days, "petrol": [ppm_fuel("petrol", d) for d in dd], "diesel": [ppm_fuel("diesel", d) for d in dd],
              "elec": [cap_on(s)[1] for s in days], "bev_home": [kwh * kpm * cap_on(s)[1] for s in days]}
    yago = end - dt.timedelta(days=364)
    c_now, c_then = cap_on(end.isoformat()), cap_on(yago.isoformat())
    nxt = month_add(dt.date.fromisoformat(caps[-1][0]), 3)
    pub = elec["public"]
    pop = elec["population"]["value"]
    running = {
        "l100": l100, "kwh_km": kwh, "km_per_mile": kpm, "series": series,
        "now": {"petrol": ppm_fuel("petrol", end), "diesel": ppm_fuel("diesel", end), "bev_home": kwh * kpm * c_now[1],
                "bev_slow_fast": kwh * kpm * pub["slow_fast"], "bev_rapid": kwh * kpm * pub["rapid"]},
        "year_ago": {"petrol": ppm_fuel("petrol", yago), "diesel": ppm_fuel("diesel", yago), "bev_home": kwh * kpm * c_then[1]},
        "elec_now": elec_row(c_now), "elec_year_ago": elec_row(c_then),
        "caps": [elec_row(c) for c in caps], "cap_stale": end >= nxt, "cap_next": nxt.isoformat(),
        "public": pub,
    }
    t = totals["all"]
    per_person = {"population": pop, "label": elec["population"]["label"], "source": elec["population"]["source"],
                  "total": t["total"] * 1e6 / pop, "measured": t["measured"] * 1e6 / pop,
                  "estimated": t["estimated"] * 1e6 / pop, "per_day_p": t["total"] * 1e6 / pop / n_days * 100}
    if segments is not None and elec.get("seg_kwh"):
        for s in segments:  # BEV of the same type, charged at home on the price cap
            k = elec["seg_kwh"][s["key"]]
            s["bev"] = {"kwh_km": k, "ppm_now": k * kpm * c_now[1], "ppm_then": k * kpm * c_then[1],
                        "year_now": s["km"] * k * c_now[1] / 100, "year_then": s["km"] * k * c_then[1] / 100}
    return running, per_person


# ================================================================ method
def month_of(d):
    return dt.date(d.year, d.month, 1)


def month_add(m, k):
    y, mo = divmod(m.month - 1 + k, 12)
    return dt.date(m.year + y, mo + 1, 1)


def days_in_month(m):
    return (month_add(m, 1) - m).days


def lag_years(day):
    """Baseline = the same weeks of the last pre-crisis year (2 Mar 2025 - 1 Mar 2026).
    Until 1 Mar 2027 that is a year earlier (364 days, 12 months: the workbook's rule);
    from w/c 1 Mar 2027, two years earlier, so the baseline never becomes a crisis week.
    Estimated months follow the same rule (month - 12 until Feb 2027, then month - 24)."""
    return 1 if day < START + dt.timedelta(days=364) else 2


def compute(prices, hmrc, cpi, dukes, ghg, end=None, elec=None):
    """Every figure on the page. Mirrors UK_Diesel_Premium.xlsx (Calc_Economy,
    Calc_PerVehicle) week by week."""
    per_km, per_litre = ghg
    latest = max(prices)
    end = end or latest
    weeks = []
    w = START
    while w <= end:
        weeks.append(w)
        w += dt.timedelta(days=7)
    if not weeks:
        stop("no weeks in the window")
    hmrc_last = max(hmrc)
    share = {"diesel": dukes["share_diesel"], "petrol": dukes["share_petrol"]}

    def base_month(m):  # same month of the last pre-crisis year (Mar 2025 - Feb 2026)
        return month_add(m, -12 if m < month_add(month_of(START), 12) else -24)

    war = [m for m in sorted(hmrc) if m >= month_of(START)]
    ratio = {f: sum(hmrc[m][f] for m in war) / sum(hmrc[base_month(m)][f] for m in war)
             for f in ("diesel", "petrol")}

    def monthly(m, f):  # all uses, ML; estimated after the last HMRC month
        if m in hmrc:
            return hmrc[m][f], False
        return hmrc[base_month(m)][f] * ratio[f], True

    def week_vol(d, f):  # road ML in the 7 days from d
        tot, est = 0.0, False
        for i in range(7):
            day = d + dt.timedelta(days=i)
            v, e = monthly(month_of(day), f)
            tot += v * share[f] / days_in_month(month_of(day))
            est = est or e
        return tot, est

    cpi_last = max(cpi)

    def cpi_ratio(d):
        lag = 12 * lag_years(d)
        m = month_of(d)
        if m in cpi:
            return cpi[m] / cpi[month_add(m, -lag)], False
        return cpi[cpi_last] / cpi[month_add(cpi_last, -lag)], True

    def ex_tax(p):
        pump, duty, vat = p
        return pump / (1 + vat / 100) - duty

    def ex_vat(p):
        return p[0] / (1 + p[2] / 100)

    rows = []
    for w in weeks:
        b = w - dt.timedelta(days=364 * lag_years(w))
        if b not in prices:
            stop(f"no DESNZ price for baseline week {b}")
        r, r_est = cpi_ratio(w)
        row = {"week": w.isoformat(), "base": b.isoformat(), "cpi": r, "cpi_est": r_est}
        est_any = False
        for f in ("diesel", "petrol"):
            v26, e26 = week_vol(w, f)
            v25, _ = week_vol(b, f)
            p26, p25 = ex_tax(prices[w][f]), ex_tax(prices[b][f])
            row[f] = {"ml": v26, "ml_base": v25, "ex_tax": p26, "ex_tax_base": p25,
                      "premium": (v26 * p26 - v25 * p25 * r) / 100,
                      "pump_extra": prices[w][f][0] - prices[b][f][0] * r,
                      "exvat_extra": ex_vat(prices[w][f]) - ex_vat(prices[b][f]) * r}
            est_any = est_any or e26
        row["estimated"] = est_any
        rows.append(row)

    n_days = len(weeks) * 7
    tot = {}
    for f in ("diesel", "petrol"):
        t = sum(r[f]["premium"] for r in rows)
        e = sum(r[f]["premium"] for r in rows if r["estimated"])
        tot[f] = {"total": t, "per_day": t / n_days, "estimated": e, "measured": t - e,
                  "est_share": e / t if t else 0.0}
    all_t = tot["diesel"]["total"] + tot["petrol"]["total"]
    all_e = tot["diesel"]["estimated"] + tot["petrol"]["estimated"]
    tot["all"] = {"total": all_t, "per_day": all_t / n_days, "estimated": all_e, "measured": all_t - all_e,
                  "est_share": all_e / all_t if all_t else 0.0}

    sm = sum(x for _, x in ECUK_SPLIT)
    split = [{"label": lab, "share": x / sm, "measured": tot["diesel"]["measured"] * x / sm,
              "estimated": tot["diesel"]["estimated"] * x / sm, "total": tot["diesel"]["total"] * x / sm}
             for lab, x in ECUK_SPLIT]

    # per vehicle by size: litres per week x summed weekly extra p/L
    sum_pump = {f: sum(r[f]["pump_extra"] for r in rows) for f in ("diesel", "petrol")}
    sum_exvat = sum(r["diesel"]["exvat_extra"] for r in rows)
    sizes = []
    for l2, l3, label, size, common, fuel in SIZES:
        van = l2 == "Vans"
        l100 = per_km[(l2, l3, fuel)] / per_litre[fuel] * 100
        km = VAN_KM if van else CAR_KM
        p = sum_exvat if van else sum_pump[fuel]
        gbp = km * 7 / 365 * l100 / 100 * p / 100
        sizes.append({"label": label, "type": "Van" if van else "Car", "fuel": fuel, "size": size,
                      "common": common, "l100": l100, "mpg": 282.481 / l100, "km": km, "gbp": gbp,
                      "per_week": gbp / len(weeks), "avg_p": p / len(weeks),
                      "basis": "excl. VAT (reclaimed), incl. duty" if van else "incl. duty and VAT",
                      "average": label.startswith("Average")})

    # per fill: nominal pump prices, latest week vs a year ago and vs before the crisis
    last = weeks[-1]
    yago = last - dt.timedelta(days=364)
    fills = []
    for label, litres, fuels, example in TANK_EXAMPLES:
        for f in fuels:
            now_p, then_p, pre_p = prices[last][f][0], prices[yago][f][0], prices[PRE_CRISIS_WEEK][f][0]
            now, ya, pc = pounds(litres * now_p / 100), pounds(litres * then_p / 100), pounds(litres * pre_p / 100)
            fills.append({"label": label, "fuel": f, "litres": litres, "example": example,
                          "now": now, "year_ago": ya, "pre_crisis": pc,
                          "extra_year": now - ya, "extra_pre": now - pc})

    # types of car (DESNZ market segments): extra since 2 Mar as the per-vehicle sizes, plus a year's fuel
    # (10,000 km) and pence per mile at the latest week's and a year-ago pump price
    segments = []
    for l3, label, example, icon in SEGMENTS:
        s = {"key": l3, "label": label, "example": example, "icon": icon, "km": CAR_KM}
        for f in ("petrol", "diesel"):
            l100 = per_km[(SEG_L2, l3, f)] / per_litre[f] * 100
            gbp = CAR_KM * 7 / 365 * l100 / 100 * sum_pump[f] / 100
            s[f] = {"l100": l100, "mpg": 282.481 / l100, "gbp": gbp, "per_week": gbp / len(weeks),
                    "year_now": CAR_KM * l100 / 100 * prices[last][f][0] / 100,
                    "year_then": CAR_KM * l100 / 100 * prices[yago][f][0] / 100,
                    "ppm_now": l100 / 100 * KM_PER_MILE * prices[last][f][0],
                    "ppm_then": l100 / 100 * KM_PER_MILE * prices[yago][f][0]}
        segments.append(s)

    hist = sorted(d for d in prices if d >= PRICE_HISTORY_FROM and d <= end)

    def breakdown(f, d):
        pump, duty, vat = prices[d][f]
        net = pump / (1 + vat / 100)
        return {"pump": pump, "duty": duty, "vat": pump - net, "rest": net - duty}

    out = {
        "window": {"start": START.isoformat(), "end": last.isoformat(),
                   "end_day": (last + dt.timedelta(days=6)).isoformat(), "weeks": len(weeks), "days": n_days,
                   "measured_to": (month_add(hmrc_last, 1) - dt.timedelta(days=1)).isoformat(),
                   "est_weeks": sum(r["estimated"] for r in rows)},
        "totals": tot, "split": split, "sizes": sizes, "segments": segments, "fills": fills, "weeks": rows,
        "gapfill": {"diesel": ratio["diesel"] - 1, "petrol": ratio["petrol"] - 1,
                    "from": min(war).isoformat(), "to": hmrc_last.isoformat()},
        "prices": {"latest": last.isoformat(), "year_ago": yago.isoformat(), "pre_crisis": PRE_CRISIS_WEEK.isoformat(),
                   "now": {f: breakdown(f, last) for f in ("diesel", "petrol")},
                   "then": {f: breakdown(f, yago) for f in ("diesel", "petrol")},
                   "pre": {f: breakdown(f, PRE_CRISIS_WEEK) for f in ("diesel", "petrol")},
                   "peak": {f: max(((prices[d][f][0], d.isoformat()) for d in prices if d >= START and d <= end))
                            for f in ("diesel", "petrol")},
                   "series": {"dates": [d.isoformat() for d in hist],
                              "diesel": [prices[d]["diesel"][0] for d in hist],
                              "petrol": [prices[d]["petrol"][0] for d in hist],
                              "diesel_duty": [prices[d]["diesel"][1] for d in hist],
                              "petrol_duty": [prices[d]["petrol"][1] for d in hist]}},
        "params": {"car_km": CAR_KM, "van_km": VAN_KM, "road_share_diesel": dukes["share_diesel"],
                   "road_share_petrol": dukes["share_petrol"], "dukes_year": dukes["year"],
                   "cpi_last": cpi_last.isoformat(), "hmrc_last": hmrc_last.isoformat(),
                   "per_litre": per_litre, "cpi_estimated_weeks": sum(r["cpi_est"] for r in rows)},
    }
    if elec:
        out["running"], out["per_person"] = running_costs(prices, per_km, per_litre, tot, n_days, last, elec, segments)
    return out


# ================================================================ fetch
def _get(url):
    req = urllib.request.Request(url, headers=UA)
    with urllib.request.urlopen(req, timeout=90) as r:
        blob = r.read(MAX_BYTES + 1)
    if len(blob) > MAX_BYTES:
        raise ValueError(f"{url} is over {MAX_BYTES // 1024 // 1024} MB; not downloaded")
    return blob


def _govuk_attachment(slug, test):
    meta = json.loads(_get(GOVUK_API + slug))
    hits = [a for a in meta.get("details", {}).get("attachments", []) if test(a)]
    if not hits:
        raise ValueError(f"no matching attachment on gov.uk/{slug}")
    return hits[0]["url"], meta.get("public_updated_at", "?")


def fetch(status):
    DATA.mkdir(parents=True, exist_ok=True)
    log = json.loads(F_FETCHLOG.read_text()) if F_FETCHLOG.exists() else {}
    today = dt.date.today().isoformat()

    # DESNZ weekly prices
    try:
        url, pub = _govuk_attachment("weekly-road-fuel-prices", lambda a: a["url"].lower().endswith(".csv")
                                     and "2018" in (a.get("title", "") + a["url"]))
        blob = _get(url)
        new = parse_prices(blob.decode("utf-8-sig"))
        old = load_prices() if F_PRICES.exists() else {}
        if old and max(new) < max(old):
            raise ValueError(f"downloaded file ends {max(new)}, before the local copy ({max(old)})")
        revised = [d.isoformat() for d in sorted(set(old) & set(new))
                   if any(abs(a - b) > 1e-9 for a, b in zip(old[d]["petrol"] + old[d]["diesel"],
                                                               new[d]["petrol"] + new[d]["diesel"]))]
        if F_PRICES.exists() and F_PRICES.read_bytes() != blob:
            shutil.copy2(F_PRICES, F_PRICES_PREV)
        F_PRICES.write_bytes(blob)
        log[F_PRICES.name] = {"url": url, "fetched": today, "published": pub, "bytes": len(blob)}
        status["fetched"]["desnz_prices"] = {"ok": True, "latest_week": max(new).isoformat(),
                                             "new_weeks": len(set(new) - set(old)), "revised_weeks": revised}
        if revised:
            status["warnings"].append(f"DESNZ revised {len(revised)} earlier week(s): {', '.join(revised[:6])}")
        print(f"  DESNZ prices: to w/c {max(new)} ({len(set(new) - set(old))} new week(s), {len(revised)} revised)")
    except Exception as e:  # noqa: BLE001
        status["fetched"]["desnz_prices"] = {"ok": False, "error": str(e)}
        status["warnings"].append(f"DESNZ prices not updated: {e}")
        print(f"  ! DESNZ prices not updated: {e}")

    # ONS CPI
    try:
        blob = _get(ONS_CPI_URL)
        cpi, rel = parse_cpi(blob.decode("utf-8-sig"))
        F_CPI.write_bytes(blob)
        log[F_CPI.name] = {"url": ONS_CPI_URL, "fetched": today, "release": rel, "bytes": len(blob)}
        status["fetched"]["ons_cpi"] = {"ok": True, "latest_month": max(cpi).isoformat(), "release": rel}
        print(f"  ONS CPI: to {max(cpi):%b %Y} (release {rel})")
    except Exception as e:  # noqa: BLE001
        status["fetched"]["ons_cpi"] = {"ok": False, "error": str(e)}
        status["warnings"].append(f"ONS CPI not updated: {e}")
        print(f"  ! ONS CPI not updated: {e}")

    # HMRC Oils Bulletin: only when gov.uk carries a file we don't have
    try:
        url, pub = _govuk_attachment("hydrocarbon-oils-bulletin", lambda a: a["url"].lower().endswith(".ods")
                                     and "oils_tab" in a["url"].lower())
        name = os.path.basename(url)
        if any(p.name == name for p in hmrc_files()):
            status["fetched"]["hmrc"] = {"ok": True, "new_file": False, "file": name}
            print(f"  HMRC: {name} already held")
        else:
            blob = _get(url)
            with tempfile.TemporaryDirectory() as td:
                tmp = Path(td) / name
                tmp.write_bytes(blob)
                v = parse_hmrc(tmp)
            (DATA / name).write_bytes(blob)
            log[name] = {"url": url, "fetched": today, "published": pub, "bytes": len(blob)}
            status["fetched"]["hmrc"] = {"ok": True, "new_file": True, "file": name, "latest_month": max(v).isoformat()}
            status["warnings"].append(f"NEW HMRC volumes ({name}, to {max(v):%b %Y}): estimated weeks shrink; "
                                      "re-check the headline before quoting it")
            print(f"  HMRC: NEW {name}, volumes to {max(v):%b %Y}")
    except Exception as e:  # noqa: BLE001
        status["fetched"]["hmrc"] = {"ok": False, "error": str(e)}
        status["warnings"].append(f"HMRC check failed: {e}")
        print(f"  ! HMRC check failed: {e}")

    F_FETCHLOG.write_text(json.dumps(log, indent=2))


# ================================================================ page
def _round(o, nd=4):
    if isinstance(o, float):
        return round(o, nd)
    if isinstance(o, dict):
        return {k: _round(v, nd) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_round(v, nd) for v in o]
    return o


def write_page(res, meta):
    tpl = TEMPLATE.read_text(encoding="utf-8")
    if "/*__LA__*/" in tpl:  # council data + map (fixed DfT 2026 Q2 / ONS 2024 inputs), baked into the template
        import la_map_payload
        lap = la_map_payload.payload()
        la = json.dumps(lap, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
        tpl = tpl.replace("/*__LA__*/", la)
    if "/*__EXTRA__*/" in tpl:  # hand-kept inputs of the story design (2026-11-11), baked into the template
        import la_map_payload
        import lejog_route
        # the Land's End to John o' Groats route, placed on the council map (lejog_route.py; hand-kept waypoints)
        extra = dict(STORY_EXTRA, route=lejog_route.route(la_map_payload.payload()["proj"]))
        tpl = tpl.replace("/*__EXTRA__*/", json.dumps(extra, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/"))
    if "/*__LOGO__*/" in tpl:  # the T&E logo the user supplied (assets/te_logo.png, made by scripts/make_logo.py)
        import base64
        tpl = tpl.replace("/*__LOGO__*/", "data:image/png;base64," + base64.b64encode((OUT / "assets" / "te_logo.png").read_bytes()).decode())
    if tpl.count("/*__DATA__*/") != 1:
        stop("template must contain /*__DATA__*/ exactly once")
    page = dict(res)
    page["weeks"] = [{"week": r["week"], "estimated": r["estimated"],
                      "diesel": r["diesel"]["premium"], "petrol": r["petrol"]["premium"],
                      "d_ml": r["diesel"]["ml"], "d_ml_base": r["diesel"]["ml_base"],
                      "p_ml": r["petrol"]["ml"], "p_ml_base": r["petrol"]["ml_base"],
                      "d_ex": r["diesel"]["ex_tax"], "d_ex_base": r["diesel"]["ex_tax_base"],
                      "p_ex": r["petrol"]["ex_tax"], "p_ex_base": r["petrol"]["ex_tax_base"]} for r in res["weeks"]]
    page["meta"] = meta
    page = _round(page)
    blob = json.dumps(page, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    html = tpl.replace("/*__DATA__*/", blob)

    OUT.mkdir(parents=True, exist_ok=True)
    (OUT / "UK_Fuel_Price_Tracker.html").write_text(html, encoding="utf-8", newline="\n")
    # Claude artifact copy: the viewer adds its own doctype/head/body.
    head = html[html.index("<head>") + 6:html.index("</head>")]
    head = "\n".join(l for l in head.splitlines()
                     if not l.strip().startswith(("<meta charset", '<meta name="viewport"')))
    body = html[html.index("<body>") + 6:html.rindex("</body>")]
    art = OUT / "artifact" / "UK_Fuel_Price_Tracker.html"
    art.parent.mkdir(exist_ok=True)
    art.write_text(head.strip() + "\n" + body.strip() + "\n", encoding="utf-8", newline="\n")
    if "<title>" not in art.read_text(encoding="utf-8")[:8192]:
        stop("artifact copy needs its <title> in the first 8KB")
    print(f"  wrote {OUT.relative_to(ROOT)} (page, artifact/) {len(html) // 1024} KB")
    # link-preview image (the page's ?card=1 view, 1200x630) via headless Edge; served by Netlify as /og_preview.png
    edge = Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")
    png = NETLIFY / "public" / "og_preview.png"
    if edge.exists():
        import subprocess
        png.unlink(missing_ok=True)   # so last week's image can't pass for this week's
        prof = Path(tempfile.gettempdir()) / "fuel_tracker_edge_profile"   # own profile, so a running Edge can't swallow the call
        r = subprocess.run([str(edge), "--headless=new", "--disable-gpu", "--hide-scrollbars", "--window-size=1200,630",
                            f"--user-data-dir={prof}", "--no-first-run",
                            "--virtual-time-budget=4000", f"--screenshot={png}", (OUT / "UK_Fuel_Price_Tracker.html").as_uri() + "?card=1"],
                           check=False, capture_output=True, timeout=90)
        import time
        for _ in range(60):  # Edge can return before the file lands; wait up to 30 s
            if png.exists():
                break
            time.sleep(0.5)
        if not png.exists():
            print(f"  [edge] exit {r.returncode}: {r.stderr[-400:]!r} {r.stdout[-200:]!r}")
    print(f"  link-preview image: {'written' if png.exists() else 'NOT written (Edge missing or failed)'}")
    return page, tpl


def write_netlify_bundle(page, tpl, hmrc, hmrc_path, dukes, ghg, cpi, cpi_release, elec):
    """Inputs for the Netlify scheduled function (netlify/lib/core.mjs): the fixed
    sources it can't fetch itself, the latest page data (served until its first run)
    and the page template, as ES modules so esbuild bundles them into the functions."""
    per_km, per_litre = ghg
    need = {(l2, l3, fuel) for l2, l3, _, _, _, fuel in SIZES} | {("Cars (by size)", "Average car", f) for f in ("diesel", "petrol")} \
        | {(SEG_L2, s[0], f) for s in SEGMENTS for f in ("diesel", "petrol")}
    inputs = {
        "hmrc": {m.isoformat(): v for m, v in sorted(hmrc.items())}, "hmrc_file": hmrc_path.name,
        "dukes": {"year": dukes["year"], "share_diesel": dukes["share_diesel"], "share_petrol": dukes["share_petrol"]},
        "per_km": {"|".join(k): per_km[k] for k in sorted(need)}, "per_litre": per_litre,
        "sizes": [list(x) for x in SIZES], "segments": [list(x) for x in SEGMENTS], "tanks": [[a, b, list(c), d] for a, b, c, d in TANK_EXAMPLES],
        "ecuk_split": [list(x) for x in ECUK_SPLIT],
        "params": {"start": START.isoformat(), "pre_crisis_week": PRE_CRISIS_WEEK.isoformat(),
                   "price_history_from": PRICE_HISTORY_FROM.isoformat(), "car_km": CAR_KM, "van_km": VAN_KM},
        "cpi": {m.isoformat(): v for m, v in sorted(cpi.items()) if m >= dt.date(2022, 1, 1)}, "cpi_release": cpi_release,
        "elec": elec,
    }
    b = NETLIFY / "bundle"
    b.mkdir(parents=True, exist_ok=True)
    head = "// Written by scripts/build_fuel_price_tracker.py - do not edit by hand.\n"
    for name, obj in (("inputs", inputs), ("data", page), ("template", tpl)):
        (b / f"{name}.mjs").write_text(head + "export default " + json.dumps(obj, ensure_ascii=False) + ";\n",
                                       encoding="utf-8", newline="\n")
    print(f"  wrote {b.relative_to(ROOT)} (inputs, data, template for the Netlify function)")


def main():
    status = {"run_at": dt.datetime.now().isoformat(timespec="seconds"), "fetched": {}, "warnings": [], "notes": []}
    if "--fetch" in sys.argv:
        print("Fetching sources")
        fetch(status)
    end = None
    if "--end" in sys.argv:
        end = dt.date.fromisoformat(sys.argv[sys.argv.index("--end") + 1])

    prices = load_prices()
    cpi, cpi_release = load_cpi()
    hmrc_path, hmrc = load_hmrc()
    dukes = load_dukes()
    ghg = load_ghg()
    elec = make_elec(load_bev_kwh(), load_bev_kwh(segments=True))
    res = compute(prices, hmrc, cpi, dukes, ghg, end, elec)

    latest = dt.date.fromisoformat(res["prices"]["latest"])
    age = (dt.date.today() - latest).days
    if age > 15:
        status["warnings"].append(f"Latest DESNZ week is {age} days old (w/c {latest}); DESNZ may not have "
                                  "published, or the fetch failed")
    if res["running"]["cap_stale"]:
        status["warnings"].append(f"Ofgem cap from {res['running']['cap_next']} not entered in OFGEM_CAPS "
                                  f"(build_fuel_price_tracker.py); BEV cost per mile uses the last rate, "
                                  f"{res['running']['elec_now']['rate']}p")
    if res["params"]["cpi_estimated_weeks"]:
        status["notes"].append(f"{res['params']['cpi_estimated_weeks']} week(s) use the latest 12-month CPI "
                                  "ratio because their month's CPI is not out yet (as the workbook)")
    prev = json.loads(F_RESULTS.read_text()) if F_RESULTS.exists() else None
    changed = prev is None or prev["prices"]["latest"] != res["prices"]["latest"] or \
        abs(prev["totals"]["all"]["total"] - res["totals"]["all"]["total"]) > 1e-6
    meta = {"built": status["run_at"], "hmrc_file": hmrc_path.name, "cpi_release": cpi_release,
            "dukes_year": dukes["year"]}
    res["meta"] = meta
    F_RESULTS.parent.mkdir(parents=True, exist_ok=True)
    F_RESULTS.write_text(json.dumps(res, indent=1, default=str))
    page, tpl = write_page(res, meta)
    write_netlify_bundle(page, tpl, hmrc, hmrc_path, dukes, ghg, cpi, cpi_release, elec)

    t = res["totals"]
    status.update({"latest_week": res["prices"]["latest"], "changed": changed,
                   "diesel_p": res["prices"]["now"]["diesel"]["pump"], "petrol_p": res["prices"]["now"]["petrol"]["pump"],
                   "all_total_m": round(t["all"]["total"], 1), "estimated_share": round(t["all"]["est_share"], 4),
                   "hmrc_file": hmrc_path.name})
    F_STATUS.write_text(json.dumps(status, indent=2))
    new_log = not F_LOG.exists()
    with open(F_LOG, "a", newline="", encoding="utf-8") as f:
        wr = csv.writer(f)
        if new_log:
            wr.writerow(["run_at", "latest_week", "diesel_pump_p", "petrol_pump_p", "diesel_m", "petrol_m",
                         "all_m", "of_which_estimated_m", "hmrc_file", "changed", "warnings"])
        wr.writerow([status["run_at"], res["prices"]["latest"], res["prices"]["now"]["diesel"]["pump"],
                     res["prices"]["now"]["petrol"]["pump"], f"{t['diesel']['total']:.1f}", f"{t['petrol']['total']:.1f}",
                     f"{t['all']['total']:.1f}", f"{t['all']['estimated']:.1f}", hmrc_path.name, changed,
                     " | ".join(status["warnings"])])

    w = res["window"]
    print(f"Window w/c {w['start']} - w/c {w['end']} ({w['weeks']} weeks; volumes measured to {w['measured_to']}, "
          f"{w['est_weeks']} estimated weeks)")
    print(f"  diesel £{t['diesel']['total']:,.1f}m (of which estimated £{t['diesel']['estimated']:,.1f}m, "
          f"{t['diesel']['est_share']:.1%}); petrol £{t['petrol']['total']:,.1f}m; "
          f"all £{t['all']['total']:,.1f}m (£{t['all']['per_day']:.1f}m/day)")
    print(f"  pump w/c {res['prices']['latest']}: diesel {res['prices']['now']['diesel']['pump']}p, "
          f"petrol {res['prices']['now']['petrol']['pump']}p; changed={changed}")
    rn, pp = res["running"], res["per_person"]
    print(f"  per person £{pp['total']:.2f} (measured £{pp['measured']:.2f}); pence per mile now: petrol "
          f"{rn['now']['petrol']:.1f}, diesel {rn['now']['diesel']:.1f}, BEV home {rn['now']['bev_home']:.1f} "
          f"(cap {rn['elec_now']['rate']}p), rapid {rn['now']['bev_rapid']:.1f}")
    for wmsg in status["warnings"]:
        print("  ! " + wmsg)


if __name__ == "__main__":
    main()
