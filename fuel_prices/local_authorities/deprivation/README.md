# BEV uptake vs deprivation and household income, by council

Built 10 Nov 2026 by `uv run --with openpyxl python scripts/build_la_deprivation.py` (checks run in the build).

**Question (user, 10 Nov 2026):** how does BEV uptake vary with council deprivation? Is uptake only a
better-off-areas story, and are poorer areas on the same S-curve?

## Sources
- **BEVs and cars:** DfT VEH0105 (licensed cars) and VEH0142 (licensed plug-in cars), by council. End of June 2026 and
  end of June 2025, in `data/la_cars/`.
- **Deprivation (England only):** MHCLG English Indices of Deprivation 2025, File 10, local authority district summaries,
  lower tier, **v2** (corrected lookup). Downloaded from gov.uk on 10 Nov 2026 to `data/la_cars/deprivation/`.
  The measure used is the IMD average score; a higher score means more deprived. Scotland and Wales have their own
  indices, which can't be compared with England's, so they're left out of the deprivation charts.
- **Household income (Great Britain):** ONS regional gross disposable household income (GDHI) by local authority,
  1997 to 2024, Table 3, GDHI per head 2024. Released 19 Aug 2026; 2024 is provisional. Same folder.
- **Savings per car:** £911.50 a year at **7,000 miles** (BEV charged at home vs petrol, week of 2 Nov 2026), from the
  Per_car inputs of `UK_LA_Car_Fuel_Costs.xlsx`, the same as the FL_LA5-9 charts.

## Assumptions
1. **All cars, counted where DVLA registers them** (Total keepership), which is the user's default.
2. **Fleet hubs:** company cars sit at leasing and fleet addresses, so every result is also shown without them.
   A fleet hub is a council where company cars were more than 25% of registered cars, now or a year ago (about twice
   the UK's 11.8%). That gives 15 councils: Windsor and Maidenhead, Rushmoor, Milton Keynes, Westminster,
   Peterborough, Slough, Stockport, South Gloucestershire, Portsmouth, Renfrewshire, Cheshire West and Chester, Exeter,
   Stirling, Leeds, and Swindon (a fleet left during the year: 19.2% BEVs to 3.8%). Hubs are left out as whole
   councils; company cars are never dropped from the councils that stay in.
3. **Which councils:** Great Britain councils with 10,000+ registered cars, 348 in all (294 in England). The City of
   London and the Isles of Scilly fall below that.
4. **Tenths:** each tenth holds an equal number of councils, not of people. Shares within a tenth are councils added
   together (total BEVs ÷ total cars).
5. **Growth:** the rise in BEV share from June 2025 to June 2026. Each tenth shows its **median council**, because
   fleets moving address swing totals (Cheshire West and Chester went from 3.4% to 20%).

## Findings (June 2026, all cars)
| England, deprivation tenth | BEV share | without fleet hubs | median growth in a year |
|---|---|---|---|
| 1 (most deprived) | 3.2% | 3.2% | +42% |
| 5 | 4.3% | 4.3% | +40% |
| 10 (least deprived) | 11.9% | 5.0% | +32% |

| Great Britain, income tenth | BEV share | without fleet hubs | median growth in a year |
|---|---|---|---|
| 1 (lowest income, £16.8k-£20.2k a head) | 3.2% | 3.2% | +43% |
| 10 (highest income) | 13.5% | 5.5% | +25% |

- **Better-off areas are ahead, but not by a mile.** Without fleet hubs, the least deprived tenth of English councils
  is at 5.0% against 3.2% in the most deprived. Most of the huge gap on raw figures (11.9% vs 3.2%) is fleets
  registered in a few wealthy areas.
- **Poorer areas are catching up.** The most deprived tenth's median council grew +42% in a year, against +32% for
  the least deprived. By income, the lowest tenth grew +43% and the highest +25%.
  - Rank correlation between income and growth: −0.51 without fleet hubs.
  - Rank correlation between deprivation and BEV share: −0.57 (more deprived, lower share).
  - Rank correlation between income and BEV share: +0.60.
- **This is the S-curve pattern:** poorer areas started later and are now climbing faster.
- **Wigan:** 3.7% BEVs, +54% in a year, 78th most deprived of 296, income £20,587 a head (company cars 5%).
- **Sheffield:** 3.9% BEVs, +37%, 56th most deprived, income £20,214 a head (company cars 7%).
- **The most deprived tenth has the most to gain:** £2.9bn a year still to save if every car switched (Birmingham,
  Bradford, Manchester, Liverpool are its largest councils). This is driver savings at prices paid, including duty.

**Not causal.** Deprived areas have fewer driveways, older cars and lower new-car buying. These charts show the
pattern, not why.

## Flourish charts (T&E palette only; each .csv has a tab-separated .txt)

### FL_DEP1_BEV_by_IMD_decile (Column chart, England)
- **Chart A, share:**
  - Template: Column chart (grouped). Labels = `Deprivation tenth (England)`; Values = `BEV share without fleet hubs (%)`
    and `BEV share of all cars (%)`.
  - Info for popups = `Councils`, `Fleet hubs`, `Largest councils`. Value labels on, suffix `%`, 1 decimal place.
  - Colours: `BEV share without fleet hubs (%): #039961`, `BEV share of all cars (%): #b4d8f4`.
  - Title: **Richer areas are ahead on BEVs, but not by as much as it looks**
  - Subtitle: Share of all cars that are battery electric, June 2026, English councils in ten equal groups from most to
    least deprived. Pale bars include councils where leasing fleets are registered.
- **Chart B, growth (same CSV):**
  - Values = `Median growth without fleet hubs (%)`, colour `#c2447a`, value labels prefix `+`, suffix `%`.
  - Title: **The most deprived areas are adopting BEVs fastest**
  - Subtitle: Rise in the share of cars that are BEVs, June 2025 to June 2026, median council in each tenth.
- Footer (both charts): Source: T&E analysis of DfT VEH0105 and VEH0142 (2026 Q2) and MHCLG English Indices of
  Deprivation 2025 (IMD average score). All licensed cars where DVLA registers them. Fleet hubs = councils where
  company cars are over 25% of registered cars (15 councils). England councils with 10,000+ cars.

### FL_DEP3_BEV_by_income_decile (Column chart, Great Britain)
- Same set-up as DEP1, with Labels = `Income tenth (Great Britain)` and popups = `Household income per head, 2024`.
- Chart B title: **Lower-income areas are catching up fastest** (+43% vs +25% a year).
- Footer: Source: T&E analysis of DfT VEH0105 and VEH0142 (2026 Q2) and ONS regional gross disposable household
  income per head, 2024 (provisional). Councils in Great Britain with 10,000+ cars, in ten equal groups.

### FL_DEP2_IMD_scatter (Scatter, England) and FL_DEP4_income_scatter (Scatter, Great Britain)
- **Bindings:**
  - X = `IMD 2025 average score` (DEP2) or `Household income per head 2024 (£)` (DEP4).
  - Y = `BEV share of all cars (%)`.
  - Name = `Council`; Color = `Group`; Size = `Cars`.
  - Popups = growth, rank or country, company cars.
- **Colours:** `Other councils: #75a1f4`, `Fleet hub: #ff8754`, `Wigan and Sheffield: #c2447a`.
- **Y axis:** fleet hubs run to 58% (Westminster). Either set Y max to 20% and say that hubs above are cut off, or
  add a Filter control on `Group` so readers can hide the fleet hubs.
- Label Wigan and Sheffield (label hide list for the rest, as on the dot chart).
- Footer as DEP1 / DEP3.

## Files
- `LA_Deprivation_BEV_all_councils.csv`: every council with all inputs. It's a reference table; no .txt copy.
- Raw downloads: `data/la_cars/deprivation/` (IoD 2025 File 10 v2, ONS GDHI 1997-2024).
