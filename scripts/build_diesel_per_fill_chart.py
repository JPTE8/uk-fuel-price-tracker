"""Flourish CSV: cost of filling a diesel tank now vs a year ago, by vehicle size.

Prices: DESNZ weekly road fuel prices, ULSD pump price incl. duty and VAT, nominal pence
per litre, latest week in data/diesel_premium/weekly_road_fuel_prices_2018-2026_published-
2026-10-20.csv (downloaded 21 Oct 2026). That file is kept apart from the one
UK_Diesel_Premium.xlsx is built from, so the workbook does not change.

Comparison week = same week a year earlier (364 days, as the workbook). Pre-crisis week =
w/c 23 Feb 2026, the last week before T&E's window opens (2 Mar).

Tank sizes: one example model per size, from published spec pages (see TANKS); the medium
car is T&E's standard 50 L fill (Params C10), not a named model.

Writes fuel_prices/diesel_premium/FL_Diesel_Per_Fill.csv (+ .txt paste copy).

Run: uv run python scripts/build_diesel_per_fill_chart.py
"""
import csv
from datetime import date, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PRICES = ROOT / "data" / "diesel_premium" / "weekly_road_fuel_prices_2018-2026_published-2026-10-20.csv"
OLD_PRICES = ROOT / "data" / "diesel_premium" / "weekly_road_fuel_prices_2018-2026.csv"  # workbook input
OUT = ROOT / "fuel_prices/diesel_premium"
PRE_CRISIS = date(2026, 2, 23)

# Chart label, example, tank litres, type, source
TANKS = [
    ("Small car", "Vauxhall Corsa 1.5 diesel", 41, "Car", "Top Gear spec page"),
    ("Medium car", "T&E's standard fill", 50, "Car", "T&E, A continent squeezed (workbook Params C10)"),
    ("Large SUV", "BMW X5 30d", 80, "Car", "Autocar India / auto-data spec pages"),
    ("Small van", "Citroën Berlingo 1.5 diesel", 50, "Van", "fastcarcheck spec page (3rd gen)"),
    ("Medium van", "Ford Transit Custom 2.0 EcoBlue (2024 on)", 55, "Van", "Top Gear spec pages"),
    ("Large van", "Ford Transit 2.0 EcoBlue", 70, "Van", "leasing spec sheet / used listing"),
]


def load(path):
    out = {}
    with open(path, encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            d, m, y = (int(x) for x in row["Date"].split("/"))
            out[date(y, m, d)] = (float(row["ULSD (Ultra low sulphur diesel) Pump price in pence/litre"]),
                                  float(row["ULSD (Ultra low sulphur diesel) VAT percentage rate"]))
    return out


prices = load(PRICES)
latest = max(prices)
year_ago = latest - timedelta(days=364)
now_p, vat_now = prices[latest]
then_p, vat_then = prices[year_ago]
pre_p, _ = prices[PRE_CRISIS]
diff_p = now_p - then_p

# Checks
checks = 0
assert latest.weekday() == 0 and year_ago.weekday() == 0; checks += 1  # Monday weeks
assert latest == date(2026, 10, 19) and year_ago == date(2025, 10, 20); checks += 1
assert vat_now == vat_then == 20; checks += 1
old = load(OLD_PRICES)
revised = {d: (old[d][0], prices[d][0]) for d in old if d in prices and abs(old[d][0] - prices[d][0]) > 1e-9}
assert not revised, f"DESNZ revised earlier weeks: {revised}"; checks += 1  # same history as the workbook's file
assert len(prices) - len(old) == (latest - max(old)).days // 7; checks += 1  # only new weeks appended
assert all(t[2] > 0 for t in TANKS) and len({t[0] for t in TANKS}) == len(TANKS); checks += 1

# Series names double as the Flourish legend, so they carry the week and price per litre.
then_name = f"Full tank, {year_ago:%b %Y} ({then_p:.1f}p a litre)"
extra_name = f"Extra in {latest:%b %Y} (+{diff_p:.1f}p a litre)"
header = ["Vehicle", then_name, extra_name, "Cost of a fill now (£)",
          "Example", "Tank (litres)", "Extra vs before the crisis (£)", "Extra excl. VAT (£)", "Tank size source"]
rows = []
for label, example, litres, kind, source in TANKS:
    # Round each fill to the penny, as paid, and take the extra as the difference, so the
    # two stacked parts add up exactly to the cost now (Flourish sums the rounded parts).
    then_gbp, now_gbp = round(litres * then_p / 100, 2), round(litres * now_p / 100, 2)
    extra_gbp = round(now_gbp - then_gbp, 2)
    assert abs(extra_gbp - litres * diff_p / 100) <= 0.01
    rows.append([label, f"{then_gbp:.2f}", f"{extra_gbp:.2f}", f"{now_gbp:.2f}", example, litres,
                 f"{litres * (now_p - pre_p) / 100:.2f}",
                 f"{litres * diff_p / (1 + vat_now / 100) / 100:.2f}" if kind == "Van" else "",
                 source])
    assert f"{float(rows[-1][1]) + float(rows[-1][2]):.2f}" == rows[-1][3]  # parts add up to the total
checks += 1
assert abs(float(rows[1][2]) - 50 * diff_p / 100) <= 0.01; checks += 1  # 50 L = workbook's per-fill tank

OUT.mkdir(parents=True, exist_ok=True)
for ext, delim in (("csv", ","), ("txt", "\t")):
    with open(OUT / f"FL_Diesel_Per_Fill.{ext}", "w", newline="", encoding="utf-8") as f:
        csv.writer(f, delimiter=delim).writerows([header] + rows)

print(f"Diesel w/c {latest:%d %b %Y}: {now_p:.2f}p; w/c {year_ago:%d %b %Y}: {then_p:.2f}p "
      f"(+{diff_p:.2f}p, +{diff_p / then_p:.1%}); w/c {PRE_CRISIS:%d %b %Y}: {pre_p:.2f}p (+{now_p - pre_p:.2f}p)")
for r in rows:
    print(r[:8])
print(f"{checks} checks passed")
