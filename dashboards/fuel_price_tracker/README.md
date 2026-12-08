# UK fuel price tracker

Weekly UK diesel and petrol pump prices, and what the 2026 oil shock has cost UK road
users since 2 Mar 2026. It updates itself every Tuesday.

- **For T&E colleagues:** private Claude artifact https://claude.ai/artifact/V75hq7c3T9i2V1CZeDCKje.
  Share it from the page's Share menu (T&E Claude accounts).
- **PUBLIC, for anyone with the link:** https://ukfuelpricetracker.netlify.app (Netlify site id
  `b76269c5-219b-4117-b226-845294e01d69`, team jpte8). The user opened it on 2026-11-04 and
  confirmed "Yes, keep it public". It stays out of search (noindex in the page, `_headers` and
  the page function). It **updates itself on Netlify** every Tuesday, even with the laptop off,
  with no human review before it goes live. To make it private again: set Visitor access to
  team login on all deploys in Netlify, and `VISIBILITY = "private"` in the deploy script.
- **Local copy:** `UK_Fuel_Price_Tracker.html` in this folder opens in any browser.

**This tracker stands alone.** It uses DESNZ, HMRC, DUKES, ONS CPI, DfT and DESNZ GHG
factors only. Never put its figures next to Dataforce or New AutoMotive figures. It uses
the same method as `fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx` (see `fuel_prices/diesel_premium/UK_Diesel_Premium_NOTES.md`).

## Design

The page uses the **T&E UK visual language of the Fleet Transition Monitor** (user's choice,
2026-11-04; source `Dashboard Fleet/web/src/styles/global.css`). Light-only, by design. Elements:

- page and brand:
  - warm paper background (#fbf5f0) and ink type
  - a sticky white header with the striped T&E UK mark and an "Internal preview" pill
- the hero:
  - a heavy question headline
  - section labels drawn as UK road signs (berry, white local, blue motorway)
- the signature object: a **forecourt price sign**, as the Fleet monitor uses a number plate.
  It follows the UK pump colour code (green label = unleaded, black = diesel), with digits in
  Oswald.
- dark facts strip, white rounded cards, pill toggles, dark tooltips, and inline colour keys
  in the text, Ember style
- a burgundy feature section for the per-vehicle figures
- "Copy data" buttons on the price and weekly charts (tab-separated values with the source)
- chart colours from the T&E palette only:
  - diesel #4d45ff
  - petrol #ff8754
  - vans #c2447a
  - fuel duty #b4d8f4
  - VAT #75a1f4
  - estimated weeks hatched in the fuel colour
- UI neutrals and burgundy come from the Fleet design system

The design lives in `scripts/fuel_price_tracker_template.html`. The Netlify page function
serves the same template.

## What it shows

**Page layout (redesigned 2026-11-05, user's request: dedicated diesel and petrol sections, more
views of the cost, types of car, icons).** Hero (pump sign + price chart) → facts strip → **Cost**
(tiles: a week / a day / a second / per person; one chart with Running total | Each week,
Both | Diesel | Petrol, £ million | £ per person) → **Diesel** (black DIESEL badge: price stats,
running total, who burns the diesel with vehicle icons, litre breakdown, fill table, per vehicle by
size incl. vans) → **Petrol** (green UNLEADED badge: same without the vehicle split) → **Your car**
(nine types of car with icons, petrol/diesel switch: extra since 2 Mar, a year's fuel now vs a year
ago, pence per mile, and the same type as a BEV charged at home) → **Per mile** → **Method**.
Icons are inline SVG symbols drawn for this page (no icon library). The previous template is not
kept in the repo; the redesign is in `scripts/fuel_price_tracker_template.html`.


1. **Pump prices.** The weekly average UK diesel and petrol price since 2024, with the
   2 Mar 2026 shock marked. Each litre is split into fuel duty, VAT, and product cost plus
   retail margin, for three weeks: before the shock (w/c 23 Feb 2026), a year ago and the
   latest week.
2. **Cost to road users since 2 Mar.** The extra spent each week on road diesel and petrol,
   compared with the same week of 2025:
   - in £m, at 2026 prices, excluding duty and VAT
   - measured and estimated weeks drawn differently (solid vs hatched)
   - totals always given with their estimated part
   - diesel also split by vehicle type (cars, vans, HGVs, buses and coaches)
3. **A full tank.** The cost of filling up in the latest week compared with a year ago and
   with before the shock. Uses pump prices as paid (not inflation-adjusted), for example
   cars and vans.
4. **Extra cost per vehicle since 2 Mar.** Petrol cars and diesel cars by engine size, and
   diesel vans by class. These are worked examples built on stated parameters.
5. **Per person** (added 2026-11-04). The all-fuel total ÷ the UK population: £102 each
   (£40 measured, £61 estimated) on 4 Nov 2026. In the facts strip and the cost section. It is
   an average across the population; businesses pay part of the total (vans, HGVs, buses).
   No per-household figure (user's call, 2026-11-04).
7. **Types of car** (added 2026-11-05, "Your car" section). The nine DESNZ 2026 GHG market
   segments (SMMT): city car, small hatchback, family hatchback, large family car, executive,
   luxury, sports, SUV or 4x4, people carrier, each with petrol, diesel and BEV factors. Per type:
   extra since 2 Mar (same method as the per-vehicle sizes, 10,000 km), a year's fuel at this
   week's vs a year-ago pump price, pence per mile, and the same type as a BEV at the Ofgem cap.
   Example models are illustrations only. E.g. family hatchback, petrol: £107 since 2 Mar, £1,333 a
   year now vs £1,037, 21.5p a mile; as a BEV 8.1p a mile, £504 a year.
6. **Running costs: per mile and the price of electricity** (added 2026-11-04, "Per mile"
   section). Pence per mile for an average petrol car, diesel car and BEV charged at home,
   weekly since January 2025; a now-vs-a-year-ago table with public charging as reference
   rows; and the Ofgem price cap by quarter, split into electricity and VAT. On 4 Nov 2026:
   petrol 21.6p (+4.8p on a year ago), diesel 21.4p (+6.0p), BEV at home 8.6p (flat),
   public slow/fast 17.7p, public rapid 25.9p (more than petrol; the page says so).

## Sources

| What | Source | How it updates |
|---|---|---|
| Pump price, duty, VAT | DESNZ *Weekly road fuel prices*, CSV 2018 on (gov.uk) | Every Tuesday, ~09:30 |
| Fuel volumes | HMRC *Hydrocarbon Oils Bulletin* Table 2c (fossil diesel and unleaded petrol clearances, ML per month) | Six-monthly. Jul–Dec 2026 expected about end of January 2027 |
| Inflation | ONS CPI D7BT (MM23) | Monthly, mid-month |
| Road share of diesel | DESNZ DUKES 2026 Table 3.2 (2025): road is 88.97% of white diesel; petrol is 100% | Annual (fixed file in `data/diesel_premium/`) |
| Fuel use by size | DESNZ 2026 GHG conversion factors, flat file | Annual (fixed file) |
| Van mileage | DfT road traffic 2025 (58.8bn van-miles) ÷ VEH1103a (4.88m LGVs) = 19,391 km/yr | Fixed parameter |
| Vehicle-type split | DESNZ ECUK 2025 Table C8 (2023 white diesel: cars 8.455, LGVs 5.486, HGVs 5.581, buses 0.697 Mt) | Fixed parameter |
| Population | ONS *Provisional population estimate for the UK: mid-2025* (69,487,000) | **By hand** (`POPULATION`); swap in the final mid-2025 figure when ONS publishes it |
| Electricity at home | Ofgem price cap, GB average electricity unit rate, Direct Debit, as paid (5% VAT to Sep 2026; no VAT 1 Oct 2026 – 31 Mar 2027). Jan 2025 – Dec 2026, every rate checked on ofgem.gov.uk 2026-11-04 (2024 pages are gone, so the series starts in 2025) | **Quarterly, by a Claude scheduled task** `uk-fuel-tracker-ofgem-cap` (28 Feb/May/Aug/Nov, 10:00): reads Ofgem's announcement, adds the row to `OFGEM_CAPS`, rebuilds, checks, republishes both copies. It never guesses a rate, and stops if Ofgem's VAT treatment differs from what the check expects |
| Public charging | Zapmap Charging Price Index, PAYG weighted average: Sep 2026 54p/kWh slow/fast, 79p rapid (page updated 7 Oct 2026) | **By hand, monthly** (`PUBLIC_CHARGING`) |
| BEV electricity use | DESNZ 2026 GHG factors, SECR kWh UK electricity for EVs, average car, BEV: 0.20358 kWh/km | Annual (fixed file) |

The fetched files are in `data/fuel_price_tracker/`. The fixed files are shared with the
workbook in `data/diesel_premium/`. The tracker never writes to `data/diesel_premium/`, so
the workbook's own inputs stay as they were.

## Method

**Cost since 2 Mar.** This is the workbook's Calc_Economy, week by week.

1. For each week from 2 Mar 2026: the week's road litres × the ex-tax price, minus the
   same week of 2025 (364 days earlier) × the 2025 ex-tax price × a CPI ratio. The CPI
   ratio is the 2026 month's CPI ÷ the 2025 month's.
2. Ex-tax price = pump ÷ (1 + VAT) − duty. Each week uses its own duty and VAT from
   DESNZ, so a duty change (for example the rise due 1 Jan 2027) is handled automatically.
3. Weekly litres: HMRC monthly volumes, spread evenly over the days of each month, then
   × the DUKES road share.
4. **Estimated weeks.** Any week that touches a month after the latest HMRC month gets an
   estimated volume: that month's 2025 volume × the average year-on-year change over the
   war months HMRC has published (currently Mar–Jun 2026: diesel −2.16%, petrol +2.12%).
   This is T&E's method, and it is an estimate, not data.
   - On 4 Nov 2026, 19 of 36 weeks are estimated: £4.25bn of the £7.07bn (60%).
5. **CPI.** If a week's month isn't out yet, the latest 12-month CPI ratio is used, as
   the workbook does.
6. **Vehicle-type split.** The ECUK 2023 shares, applied uniformly to the diesel total.

**From w/c 1 Mar 2027 (new rule, not in the workbook).** "The same week a year earlier"
would then be a crisis week. So from w/c 1 Mar 2027 each week is compared with the same
week of **2025** (728 days earlier), with a 24-month CPI ratio. Estimated months likewise
use the 2025 month. The check script tests this boundary. **Open decision for the
user:** keep comparing with the last pre-crisis year, or restart the window. Nothing
changes before March 2027.

**Per vehicle.** This is the workbook's Calc_PerVehicle. Extra £ = litres per week ×
the summed weekly extra price, where:

- litres per week = km a year × 7/365 × L/100km ÷ 100
- extra price = this week's price − the same week of 2025 × CPI ratio
- cars: 10,000 km a year (T&E's EU assumption), pump price including duty and VAT
- vans: 19,391 km a year, price excluding VAT (businesses reclaim it) but including duty
- L/100km = DESNZ 2026 kg CO2e per km ÷ kg CO2e per litre (diesel 2.58354, petrol 2.075)
- uses pump prices only, so it rests on no estimated volumes

**Per person.** All-fuel total (and its measured and estimated parts) × 1,000,000 ÷ the
ONS population. Pence a day = per person ÷ days in the window × 100.

**Cost per mile** (`running_costs()` in the build, `runningCosts()` in core.mjs).

- petrol and diesel: L/100km ÷ 100 × 1.609344 × the week's pump price (incl. duty and VAT).
  L/100km is the average-car row of the per-vehicle chart (petrol 7.78, diesel 6.68).
- BEV at home: 0.20358 kWh/km × 1.609344 × the Ofgem cap in force on the week's Monday.
- public charging: the same kWh per mile × Zapmap's latest PAYG average (one reading; no
  year-ago figure).
- "a year ago" = 364 days earlier, as for the fill table. Not inflation-adjusted.
- Standing charges are left out (paid whether or not a car is charged), as are cheaper
  overnight tariffs (the page says a cheaper tariff would cost less).
- If a quarter starts with no cap entered, the last rate is kept, the page says so, and the
  build (status.json) and the Netlify function (status) warn.

**Per fill.** Litres × pump price (pence as paid), rounded to the penny. The latest week
is compared with 364 days earlier and with w/c 23 Feb 2026. Tank sizes match
`fuel_prices/diesel_premium/FL_Diesel_Per_Fill.csv` (41/50/80 L cars, 50/55/70 L
vans). Petrol cars use the same tank sizes.

## Files

| File | Role |
|---|---|
| `scripts/build_fuel_price_tracker.py` | Fetches (with `--fetch`), recalculates, writes the page, artifact copy, `netlify/bundle/`, `data/fuel_price_tracker/tracker_results.json`, `status.json` and `update_log.csv` |
| `scripts/fuel_price_tracker_template.html` | Page design (`/*__DATA__*/` placeholder). Charts are hand-drawn SVG, with no chart library |
| `scripts/check_fuel_price_tracker.py` | Independent checks (75 on 5 Nov 2026); exit 0 = all passed |
| `scripts/deploy_fuel_price_tracker.py` | Netlify deploy. `VISIBILITY = "public"` (2026-11-04): deploys, then checks the page answers 200 with the new week, the Per mile section and noindex. `"private"` restores the lock gate (refuses unless 401) |
| `dashboards/fuel_price_tracker/artifact/` | The copy published to the Claude artifact |
| `netlify/lib/core.mjs` | JavaScript copy of the Python `compute()`, for the Netlify function. Check F proves the two agree field by field |
| `netlify/functions/update-tracker.mjs` | Netlify **scheduled function**, Tuesdays 09:45 UTC: fetches DESNZ + ONS, recalculates, sanity-checks, stores the page data in Netlify Blobs (store `fuel-tracker`, keys `data`, `status`, `log`) |
| `netlify/functions/page.mjs` | Serves `/`: the template filled with the newer of the Blobs data and the bundled data |
| `netlify/bundle/` | Written by the build: `inputs.mjs` (HMRC volumes, DUKES shares, GHG factors, parameters, CPI fallback), `data.mjs`, `template.mjs`. Don't edit by hand |
| `netlify/package.json`, `netlify.toml` | `@netlify/blobs` 11.1.5 (pinned). Run `npm install` in `netlify/` once before deploying |

Run by hand:

```bash
uv run --with openpyxl python scripts/build_fuel_price_tracker.py --fetch
```
```bash
uv run --with openpyxl python scripts/check_fuel_price_tracker.py
```
```bash
uv run python scripts/deploy_fuel_price_tracker.py
```

Preview: `.claude/launch.json` → "fuel-price-tracker" (port 8766).

## What the check covers

- **A. Same answers as the workbook.** On the workbook's own inputs (window to w/c 14 Sep
  2026), the tracker reproduces UK_Diesel_Premium.xlsx to 1e-9 (since 2026-11-05 the frozen
  September copy in `fuel_prices/diesel_premium/_frozen/`; the live workbook is extended by `update_diesel_premium_workbook.py`):
  - £3,398.2m diesel, of which £1,380.3m estimated, and £1,571.6m petrol
  - £284 per van and £122 per car
  - the eight diesel sizes in FL_Diesel_Premium_By_Size
  - the stdlib loaders read the same prices and HMRC volumes as the workbook
- **B. Separate re-derivation.** A day-by-day calculation written separately gives the same
  totals, estimated parts, gap-fill ratios and per-vehicle figures. Per-fill figures and
  the litre breakdown are recomputed from scratch.
- **C. Sources.** VAT, duty, HMRC 2025 diesel (25–28bn L), DUKES shares, continuous weeks,
  plausible prices. It warns if the latest week is over 15 days old or duty changed.
- **D. Page.** The embedded figures equal the results file and the Netlify bundle, the title,
  noindex, T&E palette colours only, and no "lorry" or bare "EV".
- **E. Stress tests.**
  - additivity
  - a fully measured window
  - +10p ex-VAT in one week = litres × 10p
  - a passed-through duty rise leaves the cost unchanged
  - a synthetic new HMRC month shrinks the estimated weeks
  - the March 2027 baseline rule
- **F. The Netlify function's JavaScript.** Run with Node on the same files, `netlify/lib/core.mjs`
  gives the same result as the Python on every field. On the workbook's inputs it gives
  £3,398.156m. Its own sanity checks pass, and the page render works. This covers the per-person
  and running-cost fields too.
- **G. Per person, electricity and cost per mile.** Re-derived by other routes: per person from
  the population; pence per mile via mpg in UK gallons; the BEV factor read from the GHG file
  separately; the cap looked up by calendar quarter for all 96 weeks. Also: the caps are
  back-to-back quarters with the right VAT, a quarter with no cap is flagged stale, the page
  carries the new figures, and the Netlify page never serves stored data from before this
  section existed.

## How the updates run

There are two routes, by the user's choice (2026-11-04: "use both"). Both apply the same
method; check F keeps them identical.

### 1. Netlify scheduled function: the public Netlify copy, laptop off

`update-tracker` runs every **Tuesday at 09:45 UTC** on Netlify (09:45 UK time in winter, 10:45 in summer; moved from 13:00 UTC on 10 Nov 2026, user's request). Each run:

1. Downloads the DESNZ CSV and ONS CPI. If CPI fails, it falls back to the bundled copy and
   says so.
2. Checks gov.uk for a new HMRC bulletin. It can't read the .ods itself, so it flags a new
   one and keeps the bundled volumes until the laptop route runs.
3. Recalculates and runs the sanity checks: totals add up, the litre split adds up, figures
   are finite and plausible, and prices don't go backwards.
4. Only if every check passes, writes the page data to Blobs. It logs every run to the
   `status` and `log` keys.

The page function serves the newer of that and the data from the last laptop deploy.
Read the last run with:

```bash
cd dashboards/fuel_price_tracker/netlify && netlify blobs:get fuel-tracker status
```

(The `netlify/` folder is linked to the site, in `.netlify/state.json`. The Blobs commands take
no `--site` flag.)

Tested in production on 4 Nov 2026, with a temporary every-minute schedule that was then
restored.

### 2. Claude scheduled task: the T&E artifact

A **Claude scheduled task**, `uk-fuel-price-tracker-weekly` ("UK fuel price tracker:
weekly update"), runs every **Tuesday at about 09:55** (cron 09:45 local plus the app's ~10 min delay; moved from 14:10 on 10 Nov 2026), after DESNZ publishes at about 09:30. If DESNZ is late, the run finds no new week and stops; the next Tuesday catches up. It
appears in the app's Scheduled section, and its prompt is in
`C:\Users\TE\.claude\scheduled-tasks\uk-fuel-price-tracker-weekly\SKILL.md`. Each run:

1. Runs the build with `--fetch`. A failed or malformed download keeps the old file and
   is listed in `status.json` warnings.
2. Runs the check. If any check fails, nothing is published.
3. Stops if `status.json` says nothing changed.
4. Republishes the artifact to the same URL.
5. Runs the Netlify deploy script (public since 2026-11-04; it checks the live page after deploying).
   Then (added 2026-11-05) extends `fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx` to the latest week
   (`update_diesel_premium_workbook.py`: same formulas, replaced only if it equals the tracker to the penny)
   rebuilds `fuel_prices/petrol_premium/UK_Petrol_Premium.xlsx` (`build_petrol_premium.py --check`) and
   `fuel_prices/fuel_shock_findings/UK_Fuel_Shock_Findings.xlsx` (`build_fuel_findings_workbook.py --check`). All three STOP
   with a clear line if the file is open in Excel; the diesel workbook also stops from w/c 1 Mar 2027 (no
   two-year baseline) and if a new HMRC bulletin moves the tracker's gap-fill ratio away from the workbook's
   fixed Mar-Jun one. Its Ofgem table ends with Oct-Dec 2026, so any Jan-Feb 2027 weeks use that rate for the
   eVan comparison (the cost figures are unaffected).
6. Reports prices, totals with their estimated part, what was fetched, and warnings.

This route also redeploys Netlify. That refreshes `bundle/`, so a new HMRC bulletin
reaches the Netlify function. It runs only while the laptop is on and the Claude app is
open. A missed run happens at
the next launch, and any later run catches up on all missed weeks, because DESNZ
publishes the whole series each time.

**When HMRC publishes (about end of January 2027),** the next laptop run downloads the new
bulletin, the estimated weeks shrink, and the Netlify deploy carries the new volumes to
the function. The report flags this. Re-check the headline
before anyone quotes it.

## Rules when quoting

- Quote a total with its estimated part ("£7.07bn, of which £4.25bn is estimated"), or
  the measured-only figure (£2.81bn to 30 Jun).
- Don't quote a single week: HMRC clearances are lumpy month to month.
- Per-vehicle figures rest on the stated distance and fuel-use parameters, so say so.
- The vehicle-type split is a fixed 2023 share, not measured.
- Per person: "the equivalent of £102 for every person in the UK", not what each person paid.
- Cost per mile: average car, stated fuel use, home charging at the price cap. Show public rapid
  charging (25.9p) alongside if public charging comes up; don't hide that it beats petrol.
- Electricity looks flat on a year ago only because VAT came off in October; before VAT it is up
  4.9%. Say so.
