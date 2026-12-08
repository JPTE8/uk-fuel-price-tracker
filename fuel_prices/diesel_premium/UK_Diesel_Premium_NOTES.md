# UK diesel premium — method note

UK recreation of T&E, *A continent squeezed* (23 Sep 2026, EU briefing; methodology
pp20–22). Workbook: `UK_Diesel_Premium.xlsx`. Build: `python scripts\build_diesel_premium.py`
(`--fetch` to pull the latest sources first; it asks before each download).
Check: `python scripts\check_diesel_premium.py` (open and save the workbook in Excel after a
rebuild first; openpyxl strips cached values).

**Standalone.** DESNZ / HMRC / DUKES / ONS CPI / DfT / Ofgem based. Nothing from the Dataforce dashboard,
not covered by `audit_dashboard.py`.

> **UPDATE 5 Nov 2026 (current).** The workbook now runs to **w/c 2 Nov 2026** (36 weeks), extended by
> `uv run --with openpyxl --with pywin32 python scripts/update_diesel_premium_workbook.py` because the original
> build needs pandas, which is blocked on this machine. Same formulas: rows were inserted inside every range in
> Excel, so the chart, the C8 drop-down and all references grew with them. Inputs refreshed from the tracker's
> fetched files (DESNZ prices to 2 Nov, ONS CPI to Sep 2026, HMRC unchanged: Jun 2026).
> One formula change: VAT on electricity is now per Ofgem quarter (Params D24:D27), because VAT came off
> electricity on 1 Oct 2026; Oct-Dec 2026 cap 26.32p added.
>
> | Window | Diesel £m | £m/day | of which estimated | Petrol £m | All £m | Per van | eVan saving | Car (6.91 L/100km) |
> |---|---|---|---|---|---|---|---|---|
> | **2 Mar - w/c 2 Nov 2026** | **4,748** | 18.8 | 2,730 (57.5%) | 2,318 | 7,066 | £394 | £936 | £169 |
>
> These equal the T&E fuel price tracker to the penny (the update script refuses to replace the file otherwise).
> The September version (to w/c 14 Sep, the figures below) is kept unchanged in `fuel_prices/diesel_premium/_frozen/` as the fixed
> reference for `scripts/check_fuel_price_tracker.py`. `check_diesel_premium.py` needs pandas and can't run here.
> Findings beyond this workbook (per person, petrol cars, every size, nine types of car, cost per mile,
> electricity) are in the companion `fuel_prices/fuel_shock_findings/UK_Fuel_Shock_Findings.xlsx`.
> The petrol twin of this workbook (same layout and formulas, petrol headline, BEV-at-home comparison for the
> average petrol car) is `fuel_prices/petrol_premium/UK_Petrol_Premium.xlsx`, built by `scripts/build_petrol_premium.py --check`.

## Headline figures (built 23 Sep 2026; superseded, see the update above)

All figures are in 2026 prices. "Ex-tax" means excluding duty and VAT. "Estimated" means the
volumes are T&E's gap-fill.

| Window (week commencing) | Weeks | Diesel £m | Diesel £m/day | of which on estimated volumes | Petrol £m | Per van, extra diesel | eVan saving |
|---|---|---|---|---|---|---|---|
| **2 Mar – 14 Sep 2026 (default)** | 29 | **3,398** | **16.7** | 1,380 (40.6%) | 1,572 | £284 | £726 |
| 2 Mar – 31 Aug 2026 (T&E's EU window, to 6 Sep) | 27 | 3,077 | 16.3 | 1,059 (34.4%) | 1,381 | £258 | £670 |
| 2 Mar – 22 Jun 2026 (measured volumes only) | 17 | 2,018 | 17.0 | 0 | 794 | £169 | £430 |

Diesel figures are road diesel only: 89.0% of HMRC diesel volumes (DUKES road share, method 4).

**Split by vehicle type (default window).** These use ECUK 2023 diesel shares, applied uniformly:

| Vehicle type | £m |
|---|---|
| Cars | 1,421 |
| Vans | 922 |
| HGVs | 938 |
| Buses | 117 |

**Per fill.** A 50 L diesel tank cost **£24.56** more in w/c 21 Sep 2026 than a year earlier:
- 195.53p/L in w/c 21 Sep 2026
- 142.02p/L in w/c 22 Sep 2025, which is 146.40p in 2026 prices

**Average diesel car** (`Calc_PerVehicle` rows 26–33). Pump prices including duty and VAT;
2025 prices in 2026 terms.

| Window | T&E assumptions (6.91 L/100km, 10,000 km/yr) | UK assumptions (8,000 miles, 6.70 L/100km) |
|---|---|---|
| Default, to 20 Sep | **£122** (£4.21/week) | £153 |
| T&E window, to 6 Sep | **£111**, the like-for-like figure next to T&E's EU €142 | £138 |

The UK column rests on NTS self-reported mileage and the parc cross-check's fuel use, so quote
the T&E column.

**Comparison with the EU.** For T&E's own window, the UK is about £16.3m/day. That is roughly
€19m/day, or about 9% of the EU's €203m/day. UK road diesel is roughly 12% of the EU's by
volume, so the UK figure is smaller than volume alone would suggest. This is a data
difference, not a method one:
- the UK's average ex-tax diesel rise was about 26p/L
- the EU figure implies about €0.39/L

## Method

1. **Premium.** For each crisis week, it is:
   - 2026 volume × 2026 ex-tax price
   - minus 2025 volume (same week, 364 days earlier) × 2025 ex-tax price × CPI ratio (2026 month ÷ 2025 month)

   This is a year-on-year change in *spending*: lower 2026 volumes reduce it. There is no parc
   data and no diesel-vs-petrol gap.
2. **Prices.** DESNZ *Weekly road fuel prices* (UK). The price dated each Monday is applied to the
   week starting that Monday. Ex-tax = pump ÷ (1 + VAT) − duty. Duty was 52.95p/L throughout
   Mar 2025–Sep 2026: the 1 Sep 2026 rise was cancelled on 20 May 2026 and the rate is held to
   31 Dec 2026.
3. **Volumes.** HMRC *Hydrocarbon Oils Bulletin* Table 2c, which gives fossil "Diesel" and
   "Unleaded petrol" clearances in ML per month.
   - Biofuels are excluded, as T&E excluded them.
   - Monthly volumes are spread evenly over the days of the month and summed into
     Monday-start weeks.
   - Clearances record when duty is paid, so individual months are lumpy (May 2026 diesel
     −15% YoY, April +7%). This nets out over the window. **Don't quote a single week.**
4. **Road share.** HMRC's "Diesel" is all full-duty (white) diesel. Since April 2022,
   construction and other sectors that lost red diesel burn some of it off-road.
   - DUKES 2026 Table 3.2 (2025): road transport is 20,508.7 kt of 23,050.6 kt white-diesel
     demand, i.e. **88.97%**.
   - The rest is commercial (979 kt), industry (1,198 kt, construction included) and offshore
     oil and gas (365 kt). 2023 gives 89.2%, so the share is stable.
   - Petrol is 100% road.
   - The share is applied to 2026 and 2025 diesel alike.
   - Sensitivity: road ÷ *final* consumption (which leaves out offshore use) gives 90.4%.
   - T&E's EU equivalent was 77% of diesel and gas oil, because there heating oil and farm
     diesel sit in the same volume.
5. **Gap-fill (ESTIMATE).** HMRC has published data only to June 2026. The bulletin is now
   six-monthly, and the next release (Jul–Dec 2026) is expected around end of January 2027,
   not confirmed.
   - For July onwards: that month's 2025 volume × the average year-on-year change over the war
     months HMRC has published (Mar–Jun 2026). That is diesel **−2.16%** and petrol **+2.12%**.
   - This is T&E's method: it applied its Eurostat volume decline (−3.2%) to each missing month's
     2025 figure.
   - Cross-check: ONS retail forecourt fuel volume ran −4.8% in July and −0.9% in August,
     averaging about −2.2% over Jul–Sep. That is consistent with the diesel ratio. The file
     `ons_retail_fuel_volume_j43v.csv` is kept for reference and is not a build input.
   - The DESNZ forecourt sales series was also checked. It is now quarterly and also stops at
     28 Jun 2026.
6. **CPI.** ONS D7BT, using the same-month ratio. The latest 12-month ratio is used where the
   2026 month isn't out yet.
7. **Split by vehicle type.** DESNZ ECUK 2025 Table C8, white diesel, 2023 (in Mt):
   - cars 8.455
   - LGV 5.486
   - HGV 5.581
   - bus 0.697

   T&E used UNFCCC-based estimates. Applying the split uniformly probably overstates cars,
   whose demand is more price-elastic.
8. **Per van.** An average UK van:
   - **Distance:** 58.8bn van-miles in 2025 (DfT road traffic, GB) ÷ 4.88m licensed LGVs (DfT
     VEH1103a, UK) ≈ 19,400 km/yr. This slightly understates it: DfT's 2019-20 survey gave
     21,200 km.
   - **Diesel fuel use:** DESNZ GHG conversion factors 2026, 0.25716 kg CO2e/km ÷ 2.58354
     kg/L = 9.95 L/100km.
   - **Diesel price:** ex-VAT, including duty.
   - **eVan:** 0.32519 kWh/km (same source) at the Ofgem cap unit rate, ex-VAT. The rates are
     27.69 / 24.67 / 26.11p incl. VAT for Jan / Apr / Jul 2026. There is no standing charge and
     no public charging. A custom depot tariff can be set on `Params`.

## Parc cross-check (`Crosscheck_Parc` sheet)

An independent, bottom-up check on the HMRC volumes. It is **not** the headline: it rests on
mileage and real-world-uplift assumptions, whereas HMRC counts litres that actually paid duty.

- **Vehicles.** DfT VEH9901, end March 2026 (published 23 Sep 2026): 9.61m diesel cars and
  4.56m diesel vans, by CO2 band and year of first registration. HGVs and buses aren't in the
  table.
- **Fuel use.** Band midpoint g/km ÷ 26.282 = L/100km. Band M (256+) has no top, so 280 g/km
  is assumed. Then add the DESNZ real-world uplift:
  - cars: 15.65–41.5% by year on NEDC figures to 2019, about 22–23% on WLTP from 2020, and a
    flat 15% before 2007
  - vans: a flat 15%
  - missing bands: cars use their own year's average; vans registered before 2012 use the
    2012 average
- **Mileage.** One average per type:
  - cars 8,000 miles (NTS0901a 2025, diesel)
  - vans 12,088 miles, i.e. DfT van traffic × TAG diesel share (93.6%) ÷ diesel vans

**Result (23 Sep 2026):**

| | Parc | HMRC route | Ratio |
|---|---|---|---|
| Cars, litres/yr | 8.29bn | 10.04bn | 83% |
| Vans, litres/yr | 7.25bn | 6.51bn | 111% |
| **Cars + vans** | **15.54bn** | **16.55bn** | **94%** |
| Cars + vans premium, default window | £2.42bn | £2.34bn | 104% |

- **The totals agree to within about 6%.** For comparison, DESNZ's own bottom-up diesel estimate
  for 2024 came out 6.9% above DUKES before being normalised to it. That supports the HMRC-based
  volumes.
- **The car/van split disagrees, but the errors roughly offset.** Cars come out low and vans
  high. Likely causes:
  - NTS mileage is self-reported and England-only
  - one flat mileage for all ages
  - the flat 15% van uplift
  - ECUK's split is for 2023
- **The parc premium is price-only.** It uses the same volume in both years, so it ignores the
  2026 demand fall. That is why its premium runs above its litres ratio.

## Where this departs from T&E

- DESNZ Monday prices are not lagged. T&E lagged the Oil Bulletin by a week.
- Volumes are HMRC clearances, not Eurostat Gross Inland Deliveries. The road share (89.0%) comes from DUKES; T&E's EU share was 77%.
- Baseline volumes are HMRC actuals, not a UNFCCC-based estimate with a seasonal profile.
- The split by vehicle type comes from ECUK, not UNFCCC.
- A per-van figure has been added; T&E did a per-car figure and a German truck.
- These are out of scope: per car, truck, scrappage, short-term measures and 2035 electrification.

## Rules

- **Estimated weeks are T&E estimates, not data.** They have the same standing as
  `Annual_Trends` §2. Never quote the default total as fully measured. Quote the measured-only
  figure, or say "of which £X is estimated".
- **One window control:** `Params!C8`. Don't add a second fixed-window table.
- Van parameters are parameters: say so when quoting the per-van figures.
- Updating before the consultation closes will mostly mean new DESNZ price weeks and new ONS
  CPI months. No new HMRC volumes are expected before about end of January 2027.

## Changelog

- 2026-09-23. Built. All 12 checks pass: the day-level Python re-derivation matches the
  workbook to 1e-9. Duty and VAT are constant across the window, and HMRC 2025 diesel is
  26,982 ML.
- 2026-09-23 (later). Checked against the user's notes from the methodology meeting. Two
  changes:
  - Added the DUKES road share (89.0%). This moves the diesel figures down by 11%.
  - Switched the gap-fill from ONS monthly retail to T&E's average-decline method. Diesel is
    near-identical; petrol rises, because HMRC petrol was up 2.1% over Mar–Jun.
  - Default diesel is now £3.82bn → **£3.40bn**; measured-only £2.27bn → **£2.02bn**.
  - All 14 checks pass, including two new DUKES road-share checks.
- 2026-09-23 (later). Added `Crosscheck_Parc`, a bottom-up check from the VEH9901 parc. The user
  asked for parc data because it shows how many vehicles are on the road.
  - Cars + vans come out at 94% of the HMRC route.
  - Headline figures are unchanged.
  - All 16 checks pass, including two new parc checks.
