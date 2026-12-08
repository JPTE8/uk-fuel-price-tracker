# Diesel premium by vehicle type — Flourish

Source: `fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx`, Calc_Economy "Diesel premium by vehicle type".
Build: `uv run --with openpyxl python scripts/build_diesel_vehicle_chart.py`. It reads
cached values, so open and save the workbook in Excel after any rebuild first. The
build makes 7 checks against the workbook's own totals.

Standalone: DESNZ / HMRC / DUKES / ONS CPI. Never put this next to Dataforce figures.

## FL_Diesel_Premium_By_Vehicle

**Template:** Bar chart, stacked (horizontal).
Paste `FL_Diesel_Premium_By_Vehicle.txt` (tab-separated) into the Data tab.

**Data bindings**
- Labels: `Vehicle type`
- Values: `Measured volumes (to 28 Jun)`, `Estimated volumes (29 Jun - 20 Sep)`
- Info for popups: `Total £m`, `£m per day`, `Share of road diesel`

**Colours** (T&E palette; overrides keyed on the series names, copied exactly)
- `Measured volumes (to 28 Jun)` → `#c2447a`
- `Estimated volumes (29 Jun - 20 Sep)` → `#b4d8f4`

**Settings**
- Number format: prefix `£`, suffix `m`, 0 decimals
- Labels: on, stack totals on (shows £1,421m / £938m / £922m / £117m)
- Legend: on, top

**Title:** Diesel's price spike has cost UK road users £3.4bn since March

**Subtitle:** Extra spent on road diesel, 2 Mar – 20 Sep 2026, compared with the same weeks
of 2025, by vehicle type (£m, 2026 prices, excluding duty and VAT)

**Footer / source:** T&E analysis of DESNZ weekly road fuel prices, HMRC hydrocarbon oils
bulletin, DESNZ DUKES 2026 (road share of diesel, 89%), DESNZ ECUK 2025 Table C8 (2023
diesel use by vehicle type, applied uniformly) and ONS CPI. HMRC volumes stop at June 2026:
the 12 weeks from 29 Jun are T&E estimates (2025 volume × the average Mar–Jun change), 41%
of the total.

**Popup**
```
<b>{{column_names.row}}</b>: £{{Total £m}}m extra on diesel since 2 Mar<br>
£{{£m per day}}m a day · {{Share of road diesel}} of road diesel
```
(Check the column names in the popup editor; Flourish sometimes renames them on import.)

**How to quote it (vehicle-type chart)**
- Only the measured bar is measured: £2.0bn to 28 Jun, of which £844m was cars, £557m HGVs,
  £548m vans (LGVs) and £70m buses and coaches.
- LGVs = vans (DESNZ ECUK's category). ECUK doesn't split LGVs by size. For a per-van
  split by size, see FL_Diesel_Premium_By_Size below (a different measure: £ per vehicle).
- For the full total, say "£3.4bn, of which £1.4bn is estimated".
- The vehicle split is a fixed 2023 share, not measured weekly. All four bars move
  together, because the split is the total multiplied by each vehicle type's share.

---

## FL_Diesel_Premium_By_Size — extra diesel cost per car and per van, by size

Build: `uv run --with openpyxl python scripts/build_diesel_size_chart.py`. It reads the
DESNZ flat file (`data/diesel_premium/ghg-conversion-factors-2026-flat-format-revised.xlsx`,
downloaded 21 Oct 2026) and the diesel workbook's cached values, and makes 12 checks. Among
them, the two averages reproduce the workbook's own per-vehicle figures exactly: the van
£284 (Calc_PerVehicle D18) and the car £122 at T&E's 6.91 L/100km (D31).

**It uses measured data only.** It rests on DESNZ weekly pump prices, which run to the end
of the window. Unlike the £3.4bn total, it uses no HMRC volumes and no estimated weeks.

**Template:** Bar chart (horizontal), one value column.
Paste `FL_Diesel_Premium_By_Size.txt` (tab-separated) into the Data tab.

**Data bindings**
- Labels: `Vehicle`
- Values: `Extra diesel cost since 2 Mar (£)`
- Info for popups: `Size`, `How common`, `Fuel use (L/100km)`, `Fuel economy (mpg)`,
  `Distance (km a year)`, `Extra per week (£)`, `Price basis`

**Colours** (T&E palette). Override by bar label, with names copied exactly:
- `Small car`, `Medium car`, `Large car` → `#75a1f4`
- `Average diesel car` → `#4d45ff`
- `Small van`, `Medium van`, `Large van` → `#ff8754`
- `Average diesel van` → `#c2447a`

**Settings:** number format prefix `£`, 0 decimals; value labels on; sort off (keep the
CSV order: cars, then vans).

**Axes**
- Value axis title: `Extra spent on diesel per vehicle, 2 Mar – 20 Sep 2026 (£)`. This is the
  x axis in the horizontal bar chart, or the y axis if you use a column chart.
- Category axis (vehicle names): no title needed.

**Title:** A large diesel van has cost £310 more to run since March

**Subtitle:** Extra spent on diesel from 2 Mar to 20 Sep 2026, compared with the same weeks
of 2025 (2026 prices). Cars include VAT; vans exclude it, because businesses claim it back.

**Footer / source:** T&E analysis of DESNZ weekly road fuel prices and DESNZ 2026 GHG
conversion factors (real-world fuel use by size), ONS CPI. Cars: 10,000 km a year (T&E's
assumption). Vans: 19,391 km a year (DfT road traffic 2025 / licensed LGVs). Car sizes by
engine size, van classes by reference weight (DESNZ definitions).

**Popup**
```
<b>{{column_names.row}}</b>: £{{value}} more since 2 Mar<br>
{{Size}} · {{How common}}<br>
{{Fuel use (L/100km)}} L/100km ({{Fuel economy (mpg)}} mpg), {{Distance (km a year)}} km a year<br>
£{{Extra per week (£)}} a week · price {{Price basis}}
```

### Assumptions

1. **Window.** Weeks commencing 2 Mar to 14 Sep 2026: 29 weeks (203 days), to 20 Sep. Each
   week is compared with the same week of 2025 (364 days earlier), with 2025 prices
   inflated to 2026 prices using ONS CPI. This matches the workbook (`Params!C8`).
2. **Fuel use by size.** DESNZ 2026 GHG conversion factors, Scope 1, kg CO2e per km, divided
   by 2.58354 kg CO2e per litre (diesel, average biofuel blend). DESNZ factors are real-world:
   test-cycle CO2 plus an uplift, weighted to the traffic on UK roads (ANPR). The workbook
   uses the same route for its average van (`Params!C16:C18`).
3. **Car sizes** follow DESNZ's diesel engine bands (methodology paper, Table 13): small
   under 1.7 L (39% of diesel cars registered 2008–25), medium 1.7–2.0 L (41%), large over
   2.0 L (20%).
4. **Van sizes** follow DESNZ's classes by reference weight (Table 20): Class I up to 1.305 t
   (2% of diesel van mileage), Class II 1.305–1.74 t (24%), Class III 1.74–3.5 t (74%).
   DESNZ's own model allocation (Table 21) puts Berlingo/Doblo-type vans in Class II and
   Transit Custom/Ducato/Relay in Class III. Diesel Class I vans are rare.
5. **Distance.** All car sizes use 10,000 km a year, which is T&E's EU assumption and the
   workbook's headline car column. All van classes use 19,391 km a year (DfT van traffic
   58.8bn vehicle-miles / 4.88m licensed LGVs). In reality, bigger vans probably drive
   further than small ones. No source splits mileage by class, so it's held the same.
6. **Price basis.** Cars are priced at the pump, including duty and VAT (a private driver's
   cost). Vans are priced excluding VAT but including duty, because VAT-registered
   operators claim the VAT back. Both match the workbook.

### Method

Extra cost = distance in the window × fuel use ÷ 100 × average extra price per litre.

The workbook does this week by week: litres per week × that week's price rise, summed.
Because litres per week are the same every week, that equals total litres × the average
weekly rise. Over the window, that average was **31.80p/L for cars (including VAT)** and
**26.50p/L for vans (excluding VAT)**.

- Distance in the window: cars 10,000 × 203/365 = **5,562 km**; vans 19,391 × 203/365 =
  **10,785 km**

### Every calculation

| Vehicle | kg CO2e/km | L/100km (÷ 2.58354 × 100) | Litres in window | × p/L | Extra cost |
|---|---|---|---|---|---|
| Small car | 0.14327 | 5.55 (51 mpg) | 5,562 × 5.55/100 = 308 | 31.80p | **£98** |
| Medium car | 0.17209 | 6.66 (42 mpg) | 370 | 31.80p | **£118** |
| Large car | 0.20905 | 8.09 (35 mpg) | 450 | 31.80p | **£143** |
| Average diesel car | 0.17265 | 6.68 (42 mpg) | 372 | 31.80p | **£118** |
| Small van (Class I) | 0.15833 | 6.13 (46 mpg) | 10,785 × 6.13/100 = 661 | 26.50p | **£175** |
| Medium van (Class II) | 0.19376 | 7.50 (38 mpg) | 809 | 26.50p | **£214** |
| Large van (Class III) | 0.28046 | 10.86 (26 mpg) | 1,171 | 26.50p | **£310** |
| Average diesel van | 0.25716 | 9.95 (28 mpg) | 1,073 | 26.50p | **£284** |

Per week = extra cost ÷ 29 (e.g. large van £10.70, large car £4.93).

### How to quote it

- The large car costs 1.5× the small car (£143 vs £98), and the large van 1.8× the small
  van (£310 vs £175). The gap comes from fuel use alone, because distance is held the same
  within cars and within vans.
- **The average car here is £118, not the workbook's headline £122.** The difference is
  fuel use: DESNZ's UK average is 6.68 L/100km, while T&E's EU figure is 6.91. Next to the
  EU €142, quote £122 (like-for-like with T&E). Use £118 when comparing sizes.
- **Car and van bars aren't like-for-like.** Vans drive about twice as far and are priced
  without VAT. Each bar shows what that owner actually paid.
- These are averages for a typical vehicle of each size, not anyone's actual bill.

---

## FL_Diesel_Per_Fill — cost of a full tank now vs a year ago (PREFERRED)

The user preferred this one to the cumulative-per-vehicle chart above (2026-10-21).

Build: `uv run python scripts/build_diesel_per_fill_chart.py` (8 checks). Prices come from
`data/diesel_premium/weekly_road_fuel_prices_2018-2026_published-2026-10-20.csv`, the DESNZ
file published 20 Oct 2026. It's kept apart from the workbook's own price file, so
UK_Diesel_Premium.xlsx is unchanged. The build checks that DESNZ revised no earlier week.
Next week's update: download the new CSV under a new dated name and point `PRICES` at it.

**It uses measured data only:** DESNZ pump prices, with no volumes and no estimates.

**Template:** Bar chart, stacked (horizontal).
Paste `FL_Diesel_Per_Fill.txt` (tab-separated) into the Data tab.

**Data bindings**
- Labels: `Vehicle`
- Values: `Full tank, Oct 2025 (142.8p a litre)`, `Extra in Oct 2026 (+56.5p a litre)`
  (the column names are the legend, built from the data, so they change with each price update)
- Info for popups: `Cost of a fill now (£)`, `Example`, `Tank (litres)`,
  `Extra vs before the crisis (£)`, `Extra excl. VAT (£)`

**Colours** (T&E palette; series names copied exactly)
- `Full tank, Oct 2025 (142.8p a litre)` → `#b4d8f4`
- `Extra in Oct 2026 (+56.5p a litre)` → `#c2447a`

**Settings:** number format prefix `£`, 2 decimals (or 0 for a slide); labels on; stack
totals on, which show the cost of a fill now. Legend on, top. Sort off.

**Axes:** value axis title `Cost of filling the tank (£)`; no title on the vehicle axis.

**Title:** Filling a family car with diesel now costs almost £100

**Subtitle:** Cost of a full tank of diesel at the pump, week of 19 October 2026 vs the same
week of 2025. Diesel is 199.3p a litre, up 56.5p (40%).

**Footer / source:** T&E analysis of DESNZ weekly road fuel prices (published 20 Oct 2026),
pump prices including duty and VAT, not adjusted for inflation. Tank sizes are example
models from published spec pages; the medium car is T&E's standard 50-litre fill.
VAT-registered businesses reclaim the VAT on van fuel.

**Popup**
```
<b>{{column_names.row}}</b> ({{Example}}, {{Tank (litres)}} litres)<br>
£{{Cost of a fill now (£)}} now, £{{Extra in Oct 2026 (+56.5p a litre)}} more than a year ago<br>
£{{Extra vs before the crisis (£)}} more than in the week before the crisis
```
For vans, add: `£{{Extra excl. VAT (£)}} more excluding VAT`.

### Assumptions

1. **Current price:** ULSD pump price, w/c 19 Oct 2026, **199.33p/L**. That's the DESNZ UK
   average, including 52.95p duty and 20% VAT.
2. **A year ago:** w/c 20 Oct 2025 (364 days earlier, as in the workbook), **142.81p/L**.
   Difference **+56.52p/L (+39.6%)**.
3. **Before the crisis:** w/c 23 Feb 2026, **141.46p/L**, the last week before T&E's window
   opens on 2 Mar. Difference +57.87p/L. It's in the popups only, because the year-ago
   comparison is the workbook's convention.
4. **Nominal prices,** because that's what people saw at the pump. The workbook's own 50 L
   figure inflates 2025 to 2026 prices with CPI. Here, CPI for Oct 2026 isn't out yet.
   With the latest 12-month CPI ratio (1.0309, Sep), the 50 L extra would be about £26.05
   in real terms instead of £28.26.
5. **Tank sizes,** one example model per size:

| Bar | Example | Tank | Source |
|---|---|---|---|
| Small car | Vauxhall Corsa 1.5 Turbo D | 41 L | [Top Gear](https://www.topgear.com/car-reviews/vauxhall/corsa-vxr/15-turbo-d-se-5dr/spec) (fastcarcheck says 40 L) |
| Medium car | T&E's standard fill | 50 L | T&E, *A continent squeezed*; workbook `Params!C10`. Golf sources disagree (45–55 L by generation), so no model is named |
| Large SUV | BMW X5 xDrive30d (G05) | 80 L | [Autocar India](https://www.autocarindia.com/cars/bmw/x5/specifications), [auto-data](https://www.auto-data.net/en/bmw-x5-g05-30d-265hp-xdrive-steptronic-7-seat-38944) |
| Small van | Citroën Berlingo 1.5 BlueHDi (3rd gen) | 50 L | [fastcarcheck](https://fastcarcheck.uk/specs/make/citroen/berlingo/268365) |
| Medium van | Ford Transit Custom 2.0 EcoBlue (2024 on) | 55 L | [Top Gear](https://www.topgear.com/car-reviews/107393/FORD/TRANSIT%20CUSTOM%20DIESEL%20ESTATE/2.0%20EcoBlue%20170%20L2%20Nugget%20Active%204dr%20Auto/spec). The older Custom had 70 L |
| Large van | Ford Transit 2.0 EcoBlue (L2 H3) | 70 L | [leasing spec sheet](https://docs.pinkcarleasing.co.uk/van-leasing/ford/transit/large-van/350-l2-fwd-2-0-ecoblue-130ps-h3-leader-van-dap) |

   These are third-party spec pages, not manufacturer sheets. Re-check them before
   publishing.

### Every calculation

Fill cost = tank litres × price per litre ÷ 100, rounded to the penny. Extra = fill now − fill a
year ago, so the two stacked parts add up exactly to the total Flourish shows (litres × 56.52p
can differ by 1p). For vans, the extra excluding VAT is the
extra ÷ 1.2.

| Vehicle | Tank | A year ago (× 142.81p) | Now (× 199.33p) | Extra (× 56.52p) | vs pre-crisis (× 57.87p) | Extra excl. VAT |
|---|---|---|---|---|---|---|
| Small car | 41 L | £58.55 | £81.73 | **£23.18** | £23.73 | |
| Medium car | 50 L | £71.41 | £99.67 | **£28.26** | £28.93 | |
| Large SUV | 80 L | £114.25 | £159.46 | **£45.21** | £46.30 | |
| Small van | 50 L | £71.41 | £99.67 | **£28.26** | £28.93 | £23.55 |
| Medium van | 55 L | £78.55 | £109.63 | **£31.08** | £31.83 | £25.91 |
| Large van | 70 L | £99.97 | £139.53 | **£39.56** | £40.51 | £32.97 |

### How to quote it

- "A 50-litre fill of diesel costs £99.67, £28 more than a year ago (DESNZ, w/c 19 Oct)."
- The extra is the same 56.5p a litre for every vehicle. Bigger tanks just multiply it, so
  the bars differ only by tank size.
- These are UK average pump prices; actual forecourt prices vary.
