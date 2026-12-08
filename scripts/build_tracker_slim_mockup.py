"""Slim redesign MOCKUP of the fuel price tracker (user's request, 2026-11-10). Not published.

Reads the live tracker's results (data/fuel_price_tracker/tracker_results.json, written by
build_fuel_price_tracker.py) and the council car counts (la_map_payload, all cars as DVLA registers
them), and writes dashboards/fuel_price_tracker/mockups/Tracker_Slim_Mockup.html.
No new numbers: everything on the page is the tracker's own figures.

Run: uv run python scripts/build_tracker_slim_mockup.py
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import la_map_payload  # noqa: E402

R = json.loads((ROOT / "data" / "fuel_price_tracker" / "tracker_results.json").read_text(encoding="utf-8"))
la = la_map_payload.payload()

# checks: the weekly premiums the chart sums must equal the tracker's totals
for fuel in ("diesel", "petrol"):
    s = sum(w[fuel]["premium"] for w in R["weeks"])
    assert abs(s - R["totals"][fuel]["total"]) < 1e-6, (fuel, s, R["totals"][fuel]["total"])
assert abs(R["totals"]["diesel"]["total"] + R["totals"]["petrol"]["total"] - R["totals"]["all"]["total"]) < 1e-6
print("  [ok] weekly premiums sum to the tracker totals")

data = {
    "window": R["window"], "totals": R["totals"], "per_person": R["per_person"], "params": R["params"],
    "prices": {**{k: R["prices"][k] for k in ("latest", "now", "then", "pre")},
               "series": {k: R["prices"]["series"][k] for k in ("dates", "diesel", "petrol")},
               "year_ago_date": R["prices"]["year_ago"]},
    "ppm": {"now": R["running"]["now"], "year_ago": R["running"]["year_ago"], "public": R["running"]["public"]},
    "weeks": [{"week": w["week"], "estimated": w["estimated"],
               "diesel": {"premium": w["diesel"]["premium"]}, "petrol": {"premium": w["petrol"]["premium"]}} for w in R["weeks"]],
    "segments": R["segments"],
    "running": {k: R["running"][k] for k in ("l100", "kwh_km", "elec_now")},
    # [code, name, country, all cars, all BEVs] as DVLA registers them
    "areas": [[a[0], a[1], a[2], a[6], a[7]] for a in la["areas"]],
    "la_q": la["q"], "built": R["meta"]["built"],
    "running_km_per_mile": R["running"]["km_per_mile"],
    "ppm_series": {k: R["running"]["series"][k] for k in ("dates", "petrol", "diesel", "bev_home")},
    # fuel tank sizes, litres, typical for each segment's example models (hand-kept from memory of the
    # makers' spec sheets, 2026-11-10: RE-CHECK each against the spec page before launch)
    "tanks": {"Mini": 36, "Supermini": 44, "Lower medium": 50, "Upper medium": 66, "Executive": 59,
              "Luxury": 76, "Sports": 45, "Dual purpose 4X4": 55, "MPV": 64},
    "public_url": "https://ukfuelpricetracker.netlify.app/",
    # BEV charging basis, as in the T&E UK briefing "Weakening the ZEV mandate will hit household budgets"
    # (Nov 2026; the user's method, 2026-11-10): 7,000 miles a year; 80% charged at home overnight at 10p per kWh,
    # 4 miles per kWh; 20% on public chargers at the tracker's slow/fast price per mile (Zapmap index).
    "bev_basis": {"home_share": 0.8, "night_rate": 10, "mi_per_kwh": 4},
    # the checkout shelf: [name, price in GBP ("tank" = 50 L of petrol this week), icon]. Hand-kept.
    # Sourced: pint (ONS average, Jan 2025), food (Defra Family Food, year to March 2025), TV licence (DCMS 2026/27).
    # Every other price is a typical figure from memory: CHECK EACH before launch.
    "shop": [["A pint of lager", 4.83, "pint"], ["A Freddo", 0.30, "choc"], ["A takeaway coffee", 3.50, "coffee"],
             ["Fish and chips", 10.00, "chips"], ["A weekend away", 250.00, "case"], ["A sausage roll", 1.35, "roll"],
             ["A week of food shopping", 33.63, "shop"], ["A cinema ticket", 8.50, "cinema"], ["A festival ticket", 280.00, "gig"],
             ["A meal deal", 3.85, "deal"], ["New trainers", 60.00, "shoe"], ["A month of streaming", 12.99, "stream"],
             ["A year's TV licence", 180.00, "tv"], ["A full tank of petrol", "tank", "pump"]],
    "shop_source": "ONS, Defra, DCMS and typical shop prices; to be checked",
    # everyday prices for "what the extra buys" (hand-kept, found 2026-11-10; RE-CHECK against the sources before launch)
    "buys": {"food_pp_week": 33.63, "food_source": "Defra Family Food, year to March 2025: food and drink bought for the home, per person per week",
             "tv_licence": 180.0, "tv_source": "colour TV licence 2026/27 (DCMS)"},
}
for name in ("slim", "story"):
    tpl = (ROOT / "scripts" / f"tracker_{name}_mockup_template.html").read_text(encoding="utf-8")
    assert tpl.count("/*__DATA__*/null") == 1
    out = ROOT / "dashboards" / "fuel_price_tracker" / "mockups" / f"Tracker_{name.title()}_Mockup.html"
    out.write_text(tpl.replace("/*__DATA__*/null", json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")), encoding="utf-8")
    print(f"  wrote {out.relative_to(ROOT)} ({out.stat().st_size / 1024:.0f} KB)")

# link-preview image (the page's ?card=1 view, 1200x630) via headless Edge, as the 1970s graphic does
import subprocess
EDGE = Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")
story = ROOT / "dashboards" / "fuel_price_tracker" / "mockups" / "Tracker_Story_Mockup.html"
png = story.with_name("og_preview.png")
if EDGE.exists():
    subprocess.run([str(EDGE), "--headless=new", "--disable-gpu", "--hide-scrollbars", "--window-size=1200,630",
                    "--virtual-time-budget=4000", f"--screenshot={png}", story.as_uri() + "?card=1"],
                   check=False, capture_output=True, timeout=90)
    print(f"  wrote {png.relative_to(ROOT)}" if png.exists() else "  [warn] link-preview image not written")
