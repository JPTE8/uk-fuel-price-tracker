# UK Fuel Price Tracker: orientation for Claude

Read this first in a new session. This is T&E's UK fuel price work: the self-updating
fuel price tracker (DESNZ weekly pump prices and the cost to road users since the 2026
oil shock), the diesel and petrol premium workbooks, London vans and local-authority fuel
costs.

It was **copied out of the UK ZEV project** (`C:\Users\TE\UK ZEV Consultation 2026`) on
2026-11-10, at the user's request. **This folder is now the live copy.** The weekly
update writes here. The copies left in the ZEV project are frozen at 10 Nov 2026, so
don't update them.

## Folder layout

```
dashboards/fuel_price_tracker/   <- the SELF-UPDATING tracker (README.md there = full method,
                                    sources, update routes, rules when quoting)
                                    STORY DESIGN LIVE since 2026-11-11 (user: "deploy the dashboard as is"):
                                    scripts/fuel_price_tracker_template.html = the mockup design + a JS adapter
                                    from the live page data; hand-kept inputs (tanks, shop, 10p overnight,
                                    7,000 mi basis) in STORY_EXTRA in build_fuel_price_tracker.py - STILL TO BE
                                    CHECKED (see mockups/IDEAS.md). Old template in scripts/_superseded/.
                                    Build also renders netlify/public/og_preview.png (headless Edge, ?card=1).
                                    Downloads don't work inside the Claude artifact (no downloads capability).
                                    RELEASE 1 (team review, 2026-11-11; built, NOT live until the user says yes -
                                    but the Tuesday task deploys whatever is built): ticker, facts row, price
                                    story, running total, LAND'S END MAP (scripts/lejog_route.py: 837 road miles,
                                    hand-kept waypoints; cars on GBP 10/20/50, BEV turns back at John o' Groats),
                                    your area, embed. Checkout, Your car, Explore the data and the old race are
                                    parked in scripts/_parked/ (release plan: mockups/IDEAS.md). 78 checks.
                                    LOGO: the real T&E logo (user supplied 2026-11-11) = assets/te_logo.png, made by
                                    scripts/make_logo.py, baked in by the build; always shown on a white badge, colours
                                    untouched, no made-up 'UK' beside it. Fact cards = tickets; 'Save as image' carries the logo.
                                    Per-mile section = STATIC CHAIN (race dropped 2026-11-11: read as range on one tank):
                                    GBP X = time commuting (DfT NTS0409 2025 car-driver commute 10.6 mi a trip, data/
                                    commute/nts0409.ods; 2 trips x 20 days a month assumed) = miles = Land's End to near X.
  artifact/UK_Fuel_Price_Tracker.html  <- published to the private Claude artifact
                                    https://claude.ai/artifact/V75hq7c3T9i2V1CZeDCKje (T&E)
  netlify/                       <- PUBLIC Netlify site ukfuelpricetracker (user: "Yes, keep it public",
                                    2026-11-04; noindex kept; THIS SITE ONLY). Linked in
                                    netlify/.netlify/state.json. Deploy ONLY via
                                    scripts/deploy_fuel_price_tracker.py (VISIBILITY flag).
                                    Scheduled function netlify/functions/update-tracker.mjs (Tue 09:45
                                    UTC, Blobs store fuel-tracker) keeps it current with the laptop off;
                                    netlify/lib/core.mjs = JS copy of compute(), kept identical by check F.
dashboards/market_dashboard/placeholder/ <- blank page the deploy script uses to create a new site
fuel_prices/
  diesel_premium/UK_Diesel_Premium.xlsx  <- UK recreation of T&E's EU diesel briefing; extended
                                    weekly by scripts/update_diesel_premium_workbook.py (Excel COM,
                                    same formulas). Sep version frozen in _frozen/ (tracker check A
                                    uses it). Method: UK_Diesel_Premium_NOTES.md. Also the diesel
                                    Flourish charts (per fill, by vehicle, by size) + README.
  petrol_premium/UK_Petrol_Premium.xlsx  <- petrol twin; scripts/build_petrol_premium.py --check
  fuel_shock_findings/UK_Fuel_Shock_Findings.xlsx <- companion findings workbook;
                                    scripts/build_fuel_findings_workbook.py --check
  london_vans/                   <- what London's diesel vans paid extra since 2 Mar 2026.
                                    CURRENT = London_Van_Fuel_Shocks_Simple.xlsx
                                    (scripts/build_london_vans_simple.py --check, 21 checks).
                                    DIESEL ONLY since 2026-11-13 (user: "get rid of the electric analysis"):
                                    to 1 Nov, London's diesel vans paid ~£90m more than a year earlier, £68m
                                    by businesses (75% Van Survey share), £503 per business van; tests
                                    £89-96m / £67-72m. The version with the electric comparison (£75m
                                    'better off') is in london_vans/_archive/ (*_2026-11-13_with_electric.*);
                                    don't bring it back unless asked.
  local_authorities/UK_LA_Car_Fuel_Costs.xlsx <- each council's cars: fuel a year if all petrol /
                                    all BEV / today. scripts/build_la_fuel_costs.py --check; Flourish
                                    FL_LA1-4 via scripts/build_la_fuel_charts.py.
data/fuel_price_tracker/         <- files the tracker fetches + status.json / tracker_results.json
data/diesel_premium/, data/la_cars/, data/london_vans/  <- fixed inputs
scripts/                         <- every build / check / deploy script (flat)
```

## Weekly update (two routes, both on)

1. **Claude scheduled task `uk-fuel-price-tracker-weekly`**: Tuesdays 09:45 (the app adds
   up to ~10 min delay). It builds with `--fetch`, runs the check, republishes the artifact,
   deploys Netlify, then updates the diesel, petrol and findings workbooks. The prompt is in
   `C:\Users\TE\.claude\scheduled-tasks\uk-fuel-price-tracker-weekly\SKILL.md`.
2. **Netlify scheduled function**: Tuesdays 09:45 UTC (09:45 UK in winter, 10:45 in summer).
   The 13:00 -> 09:45 change only goes live with the next successful deploy.

DESNZ publishes at about 09:30 on Tuesdays. If it's late, the run finds no new week and stops.

There's also a quarterly task, `uk-fuel-tracker-ofgem-cap` (28 Feb/May/Aug/Nov), which adds
the next Ofgem cap to `OFGEM_CAPS` in the build. Ofgem caps, Zapmap and population are
hand-kept in the build.

**Netlify:** production deploys work again (2026-11-11). If one ever returns 'Forbidden'
(team out of credits, as on 10 Nov), report it and carry on; don't work around it.

## Rules that must not get broken

- **These figures are DESNZ / HMRC / ONS based.** Never mix them with Dataforce or New
  AutoMotive figures.
- **HMRC volumes stop at June 2026** (six-monthly bulletin; next one ~end Jan 2027). Every week
  from 29 Jun on rests on **gap-fill: T&E's estimate, not data** (2025 volume x the average
  Mar-Jun YoY change). Quote a total with its estimated part ("£7.37bn, of which £4.55bn is
  estimated") or the measured-only figure. Don't quote a single week.
- **Per-vehicle figures rest on stated parameters** (DfT mileage, DESNZ GHG factors, Ofgem cap);
  say so when citing. The vehicle-type split is a fixed 2023 share, not measured.
- **From w/c 1 Mar 2027** the diesel and petrol workbooks have no two-year baseline and STOP.
  The tracker's baseline then becomes the same week of 2025. This is an open decision for
  the user.
- **The penny rounding is half up everywhere** (Python, JS, Excel; fixed 2026-11-10 after
  50 L x 198.19p = £99.095 split the tracker and the workbooks).
- **Pandas is blocked by app control on this machine.** Use the stdlib + `openpyxl` via
  `uv run --with openpyxl` (+ `--with pywin32` for Excel recalcs). `build_diesel_premium.py`,
  `check_diesel_premium.py` and `build_london_vans.py` need pandas and can't run.
- **Before overwriting a workbook**, check it isn't open in Excel. The scripts STOP if it is;
  ask the user to close it and don't work around it.
- **Words:** say BEV (not EV), HGV (not lorry), "business tariff" for vans. Charts use the T&E
  Flourish palette only.
- **Never change a published artifact, Netlify site or workbook without asking.** Propose the
  change in chat and act only on an explicit yes. (The scheduled weekly update is pre-approved.)

## Check after any change

```
uv run --with openpyxl python scripts/build_fuel_price_tracker.py
uv run --with openpyxl python scripts/check_fuel_price_tracker.py
```

## Inbox

`inbox/` is where the user drops new files (data, PDFs, requests). When asked to "look at the inbox", read what is
there, say what each file is and where it belongs, and file it only after the user agrees. Never overwrite live data
files or published pages from the inbox without asking.
