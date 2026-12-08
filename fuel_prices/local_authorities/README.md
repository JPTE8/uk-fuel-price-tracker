# Local areas' car fuel bills: petrol vs BEVs

`UK_LA_Car_Fuel_Costs.xlsx` (built 9 Nov 2026 by `scripts/build_la_fuel_costs.py --check`).

**Question (user's note, 9 Nov 2026):** for each local authority, what do its cars cost to fuel a
year if all were petrol, if all were BEVs, and today with the actual split; best five, worst five,
Wigan (Makerfield) and Sheffield (Louise Haigh); the UK total for ~35 million cars.

## Sources
- DfT VEH0105 (licensed cars by fuel, keepership, local authority) and VEH0142 (plug-in cars), 2026 Q2,
  downloaded from gov.uk on 9 Nov 2026 to `data/la_cars/`.
- Per-car costs from the T&E fuel price tracker: DESNZ petrol price (week of 2 Nov 2026, 172.78p),
  DESNZ 2026 average-car fuel use (7.78 L/100 km; BEV 0.204 kWh/km), Ofgem cap (26.32p/kWh, Oct-Dec 2026).

## Assumptions
1. Every car drives 10,000 km a year (T&E's assumption; DfT publishes no mileage by council).
2. A year of petrol = £1,345; a year of electricity for a BEV charged at home = £536; saving £809 a car.
   At 7,000 miles a year the saving is about £911; £1,000 needs about 7,700 miles.
3. Areas are compared on **privately kept cars**: company cars (half of BEVs) are registered at leasing
   addresses (on all cars Westminster is 58% BEV, Windsor and Maidenhead 40%).
4. Every non-BEV car (petrol, diesel, hybrid, plug-in hybrid, range extender) is costed as petrol.
5. Best/worst five: Great Britain only (the ZEV mandate covers GB), areas with 10,000+ private cars.
6. Wigan stands in for Makerfield; Sheffield contains Sheffield Heeley. The data is by council.

## Headline figures
| | |
|---|---|
| UK cars (all keepers) | 34.9m, of which 2.02m BEVs (5.8%) |
| If every car ran on petrol | £46.9bn a year |
| If every car were a BEV | £18.7bn a year |
| Difference | **£28.2bn a year** |
| Saved already by today's BEVs | £1.6bn a year |

| Area (private cars) | BEV share | Fuel bill today | Still to save a year |
|---|---|---|---|
| Best: Westminster, Camden, Kensington and Chelsea, Rushcliffe, Barnet | 7.7% - 5.4% | | |
| Worst: Na h-Eileanan Siar, Blaenau Gwent, Shetland, Merthyr Tydfil, Leicester | 1.3% - 1.7% | | |
| Wigan (Makerfield) | 3.1% (175th of 348) | £208m | £124m |
| Sheffield | 3.0% (202nd of 348) | £294m | £175m |

Not a forecast or a measured bill: running costs at this week's prices. Never mix with Dataforce or
New AutoMotive figures.

## Flourish charts

Built by `uv run --with openpyxl python scripts/build_la_fuel_charts.py` from the checked workbook (run
`build_la_fuel_costs.py --check` first). Each chart has a `.csv` and a tab-separated `.txt` for pasting.
Colours: T&E palette only.

### FL_LA1_BEV_Share_Best_Worst (Bar chart, horizontal)
- Template: Bar chart. Labels = `Area`; Values = `BEV share of private cars (%)`; Info for popups = `BEVs`, `Rank in Great Britain`, `Group`.
- Keep the data order (don't sort). Value labels on, suffix `%`, 1 decimal place.
- Colour overrides (by row label):
  `Westminster: #039961`, `Camden: #039961`, `Kensington and Chelsea: #039961`, `Rushcliffe: #039961`, `Barnet: #039961`,
  `Wigan (Makerfield): #c2447a`, `Sheffield (Sheffield Heeley): #c2447a`, `Great Britain average: #75a1f4`,
  `Leicester: #ff8754`, `Merthyr Tydfil: #ff8754`, `Shetland Islands: #ff8754`, `Blaenau Gwent: #ff8754`, `Na h-Eileanan Siar: #ff8754`.
  Fallback series override: `BEV share of private cars (%): #75a1f4`.
- Title: **Wigan and Sheffield sit mid-table on BEVs**
- Subtitle: Share of privately kept cars that are battery electric, end of June 2026. Best five, worst five and Great Britain average (areas with 10,000+ private cars).
- Footer: Source: T&E analysis of DfT VEH0105 and VEH0142 (2026 Q2). Privately kept cars only: company cars are registered at leasing addresses. Great Britain only (the ZEV mandate area). Wigan includes Makerfield; Sheffield includes Sheffield Heeley.

### FL_LA2_UK_Fuel_Bill (Column chart)
- Template: Column chart. Labels = `Case`; Values = `£bn a year`; Info for popups = `Note`. Value labels on, prefix `£`, suffix `bn`.
- Colour overrides: `If every car ran on petrol: #ff8754`, `Today (5.8% BEVs): #75a1f4`, `If every car were a BEV: #039961`.
- Title: **Switching every car to electric would save £28bn a year in fuel**
- Subtitle: What the UK's 34.9 million cars cost to fuel a year, at this week's prices
- Footer: Source: T&E analysis of DfT VEH0105/VEH0142 (2026 Q2), DESNZ weekly fuel prices (w/c 2 Nov 2026), DESNZ 2026 conversion factors, Ofgem price cap. 10,000 km a car a year; petrol £1,345, BEV charged at home £536. Not a forecast.

### FL_LA3_Wigan_Sheffield (Bar chart, grouped)
- Template: Bar chart (grouped). Labels = `Area`; Values = `Today`, `If every car were a BEV`; Info for popups = `Still to save a year (£m)`. Value labels on, prefix `£`, suffix `m`.
- Colour overrides: `Today: #ff8754`, `If every car were a BEV: #039961`.
- Title: **Wigan's drivers could keep £124m a year, Sheffield's £175m**
- Subtitle: Fuel bill a year for privately kept cars: today vs if every car were a BEV charged at home, £ million
- Footer: Source: T&E analysis of DfT VEH0105/VEH0142 (2026 Q2), DESNZ, Ofgem. 10,000 km a car a year. Wigan includes Makerfield; Sheffield includes Sheffield Heeley. Council-level data.

### FL_LA4_All_Areas (Projection map or Table)
- Map: Projection map, UK local authority districts (regions). Join on `ONS code`; colour by `BEV share (%)`, sequential scale `#b4d8f4` to `#4d45ff`; popups = all other columns.
- Check the join: councils merged since 2021 (Cumberland, Westmorland and Furness, North Yorkshire, Somerset) have new codes; if Flourish's boundary file is older they show as gaps.
- Or: Table template with search, sorted by `BEV share (%)`.
- Title: **How far each area has switched to BEVs** · Footer as FL_LA1. Northern Ireland is included here but outside the GB ZEV mandate.

## Fact-sheet charts at 7,000 miles (added 10 Nov 2026)

The user's choice for the petrol fact sheet: **7,000 miles a car a year (11,265 km)** instead of the
workbook's 10,000 km. Built by `uv run --with openpyxl python scripts/build_la_fuel_charts_7k.py`, which
reads the checked workbook and does not change it. Every pound figure is the workbook's x 1.12654 (costs
scale with distance); the per-car costs are also recomputed from the Per_car inputs and must agree.
Same prices (w/c 2 Nov 2026). At 7,000 miles: petrol £1,515, BEV at home £604, saving **£911** a car;
UK £52.9bn vs £21.1bn = **£31.8bn** a year. The tracker still uses 10,000 km (£809 a car), so the two differ.
Add the source of the 7,000-mile average to the footers before publishing.

### FL_LA5_7k_Per_Car (Column chart)
- Template: Column chart. Labels = `Car`; Values = `£ a year`; Info for popups = `Note`. Value labels on, prefix `£`, no decimals.
- Colour overrides: `Petrol car: #ff8754`, `BEV charged at home: #039961`. Fallback: `£ a year: #75a1f4`.
- Title: **A BEV charged at home saves its driver about £900 a year**
- Subtitle: What it costs to fuel an average car for a year, 7,000 miles, at this week's prices
- Footer: Source: T&E analysis of DESNZ weekly fuel prices (w/c 2 Nov 2026, petrol 172.78p), DESNZ 2026 conversion factors (average car), Ofgem price cap (Oct-Dec 2026, 26.32p/kWh). 7,000 miles a year. Home charging; standing charge left out.

### FL_LA6_7k_UK_Fuel_Bill (Column chart)
- Template: Column chart. Labels = `Case`; Values = `£bn a year`; Info for popups = `Note`. Value labels on, prefix `£`, suffix `bn`, 1 decimal place.
- Colour overrides: `If every car ran on petrol: #ff8754`, `Today (5.8% BEVs): #75a1f4`, `If every car were a BEV: #039961`.
- Title: **Switching every car to electric would keep £32bn a year in drivers' pockets**
- Subtitle: What the UK's 34.9 million cars cost to fuel a year, 7,000 miles each, at this week's prices
- Footer: Source: T&E analysis of DfT VEH0105/VEH0142 (2026 Q2), DESNZ weekly fuel prices (w/c 2 Nov 2026), DESNZ 2026 conversion factors, Ofgem price cap. 7,000 miles a car a year; every non-BEV costed as petrol, BEVs charged at home. Not a forecast.

### FL_LA7_7k_Wigan_Sheffield (Bar chart, grouped)
- Template: Bar chart (grouped). Labels = `Area`; Values = `Today`, `If every car were a BEV`; Info for popups = `Still to save a year (£m)`. Value labels on, prefix `£`, suffix `m`, 0 decimal places.
- Colour overrides: `Today: #ff8754`, `If every car were a BEV: #039961`.
- Title: **Wigan's drivers could keep £139m a year, Sheffield's £197m**
- Subtitle: Fuel bill a year for privately kept cars: today vs if every car were a BEV charged at home, £ million
- Footer: Source: T&E analysis of DfT VEH0105/VEH0142 (2026 Q2), DESNZ, Ofgem. 7,000 miles a car a year, prices w/c 2 Nov 2026. Privately kept cars. Wigan includes Makerfield; Sheffield includes Sheffield Heeley. Council-level data.

### FL_LA8_7k_Council_Dots (Scatter, beeswarm) - the dot plot the user liked (10 Nov 2026)
Flourish version of the tracker mockup `dashboards/fuel_price_tracker/mockups/Council_Dots_Mockup.html`: one dot
per GB council (348 with 10,000+ private cars), placed by BEV share, sized by cars. Highlighted rows sit at the
bottom of the file so Flourish draws them on top - keep the data order.
- Template: **Scatter**. Bindings: X values = `BEV share of private cars (%)`; Y values = `Row` (one category, gives the
  single swarm); Name = `Council`; Color = `Group`; Size = `Private cars`; Info for popups = `Private cars`, `BEVs`,
  `Rank in Great Britain`, `Fuel bill today (£m a year)`, `Still to save (£m a year)`.
- Dots: turn on the beeswarm layout (spreads overlapping dots along the categorical Y axis). Dot size range about
  2-14 px; opacity about 0.85 (Flourish sets one opacity for all dots).
- Colour overrides (by `Group`): `Top five: #039961`, `Bottom five: #ff8754`, `Wigan and Sheffield: #c2447a`,
  `Other councils: #75a1f4`.
- X axis: min 1, max 8, suffix `%`, title `BEV share of privately kept cars, end of June 2026`. Y axis: hide title and labels.
- Reference line on X at `3.17`, colour `#034538`, dashed, label `GB average 3.2%`.
- Labels: label only `Wigan (Makerfield)` and `Sheffield (Sheffield Heeley)` (and optionally Westminster and
  Na h-Eileanan Siar as the ends). Legend on.
- Title: **Four in five areas have barely started switching to BEVs**
- Subtitle: Each dot is a council area in Great Britain, sized by its number of privately kept cars. Switching every remaining car would keep £26.2bn a year in drivers' pockets: Wigan £139m, Sheffield £197m.
- Footer: Source: T&E analysis of DfT VEH0105 and VEH0142 (2026 Q2), DESNZ weekly fuel prices (w/c 2 Nov 2026), DESNZ 2026 conversion factors, Ofgem price cap. Privately kept cars only (company cars are registered at leasing addresses). GB council areas with 10,000+ private cars. 7,000 miles a car a year; every non-BEV costed as petrol, BEVs charged at home. Wigan includes Makerfield; Sheffield includes Sheffield Heeley.
- Numbers behind the title: 277 of 348 areas (80%) are between 2% and 4%; GB average 3.17% (all 350 GB areas' private cars).
- **Created in Flourish 10 Nov 2026 (user's go-ahead):** `202611_LA_BEV_Council_Dots_7k_miles`, id 30865881,
  https://app.flourish.studio/visualisation/30865881/edit. Data = FL_LA8_7k_Council_Dots.csv; settings as above. Labels:
  every council except Wigan, Sheffield, Westminster and Na h-Eileanan Siar is on the label hide list. Ask before changing it.
- **REDONE 10 Nov 2026 as a SAVINGS chart (user: "the whole point is the cost savings from BEVs", wanted more labels).**
  Same Flourish id 30865881, data now `FL_LA9_7k_Savings_Dots.csv` (slim, 696 rows = each council twice):
  Row `Saved today` (BEVs x £911 a year; £0.86bn across the 348) vs `If all switched` (remaining private cars x £911;
  £26.2bn, 30.6x). X = `£m a year`, LOG scale £0.1m-£500m, prefix £ suffix m; Y = `Row` (beeswarm); Color = `Group`
  (`Saved today: #039961`, `If all switched: #75a1f4`, `Wigan and Sheffield: #c2447a`); Size = `Private cars`.
  Labels: Wigan, Sheffield, Birmingham, Leeds, Manchester, Glasgow, Edinburgh, Cardiff, Bristol, Liverpool,
  Buckinghamshire (most saved today), Na h-Eileanan Siar (least); every other council on the hide list.
  Title: "BEVs already save drivers £0.9bn a year. Switching every car would save £26bn." FL_LA8 is the old version.
