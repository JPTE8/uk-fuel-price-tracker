# London's vans and the 2026 oil shock: method note

## CURRENT (13 Nov 2026): DIESEL ONLY

The user asked to "just do how much diesel has paid, get rid of the electric analysis". So
`London_Van_Fuel_Shocks_Simple.xlsx` now answers only one question: how much more London's diesel vans have
paid for fuel since the oil shock, against the same weeks a year earlier.

- **Line:** "Since the oil shock began (2 March to 1 November 2026), London's diesel vans have paid about
  £90m more for fuel than in the same weeks a year earlier, £68m of it by London's businesses: about £503
  per business van."
- **Figures:** £89.8m all vans; £67.7m business-kept (75.4%, Van Survey 2019-20); £503 per business van;
  £0.28m a day. Average real rise 29.2p/L. 305m litres over 35 weeks.
- **Tests (Sensitivity D1-D5):** £89-96m all vans, £67-72m businesses. Every test except prices of the
  day is above central. Pump prices are measured; only the volume, baseline and inflation choices move it.
- **What was removed:** the electric-van comparison (business electricity prices, public charging, the
  £75m "better off" figure, the £90m work-use case), and the Data_Elec and Data_VanUse tabs. Removing
  them didn't change the diesel figures. The version with them is in `_archive/`
  (`*_2026-11-13_with_electric.*`).
- **Workbook layout:** Step_by_step (figures to quote + 7 rows), Read_me, Workings (4 steps; 25 inputs
  and sums), Sensitivity, Weekly, Checks (21), Sources, Data_Diesel, Data_CPI, Data_Boroughs.
- Everything below this section is history. Its electric figures are no longer in the workbook.

Workbook: `London_Van_Fuel_Shocks.xlsx` (this folder).
- Build: `python scripts\build_london_vans.py`
- Check: `python scripts\check_london_vans.py`. This re-derives every figure in plain Python
  from the raw files, recalculates the workbook in a new hidden Excel instance, and compares.
  It then runs seven stress tests on `Params` (window, tariff band, public charging,
  calorific basis, DUKES scaling, eVan uplift, pre-shock weeks, traffic) and caches the values.
  602 checks, 0 failed (12 Oct 2026).

## CURRENT (11 Nov 2026): `London_Van_Fuel_Shocks_Simple.xlsx`, simplified for reviewers

The easy-to-follow version, same method. On 11 Nov the user asked to make it "easier to follow for a
reviewer" and whether it needs "that many variables". It doesn't, so:
- **34 inputs + 41 sums -> 16 inputs + 24 sums** on Step_by_step (3 of the 16 only show how up to date
  the price data is; 2 are only for the work-use figure). Five steps: litres -> km and kWh -> prices ->
  add up the weeks -> business share.
- **Roll-forward dropped.** DESNZ's 2024 London diesel is used for 2026 as it stands. The old 2024 -> 2026
  roll-forward (DfT traffic, electric and petrol van shares: 9 inputs, 8 sums) moved it by +0.3%,
  because traffic growth and electric uptake almost cancel.
- **Electric km now come from litres** (/ 9.95 L/100km, DESNZ GHG average van) rather than DfT traffic x
  fleet shares. Cross-check (Sensitivity X13): 90% of DfT's London van km, in line with ~92% of vans
  being diesel.
- **ktoe -> litres is one row** (V2 = 41.868 / 45.76 x 1,202 / 1,000, DUKES A.1/A.3).
- **Test-only inputs moved to the Sensitivity tab:** pre-shock baseline, public charging, net CV, and the
  DfT cross-check. It has six main tests + the low case, and four smaller tests listed with their live
  effect.
- **Tabs merged.** The Electricity tab is now Part A of Weekly; Data_Fleet is gone.
- **Bug fixed.** A note starting with "=" showed #NAME?; the build now refuses such notes.
- **Results.** 38 checks, all OK, no Excel errors.
- **Previous version** (6 Nov workbook + script) is in `_archive/`.

- **Later the same day (user: "step by step is too long, there's too much").** Step_by_step is now a
  one-page summary: ten numbered rows in four steps, each a live link. The full inputs-and-sums detail
  moved to a new **Workings** tab, which is the old Step_by_step. Short_version was folded into
  Step_by_step, so it no longer exists.

Tabs: Step_by_step -> Read_me -> Workings -> Sensitivity -> Weekly -> Checks -> Sources -> Data_ tabs.

- Build + Excel check: `uv run --no-project --with openpyxl --with pywin32 python scriptsuild_london_vans_simple.py --check`
  (stdlib + openpyxl: pandas is blocked by app control here, so `build_london_vans.py` /
  `check_london_vans.py` no longer run. The original workbook below is frozen at 5 Oct.)
- Prices and CPI are read fresh from the newest files in `data/london_vans/`. The other inputs
  are the values the original build extracted, read from the original workbook's Src_ sheets.
  The sub-national 2024 sheet and QEP are re-read from the raw xlsx files and must match.
- **Headline, window 2 Mar - 1 Nov 2026 (35 weeks, last week counted w/c 26 Oct), Sep 2026 prices:**
  - Business-kept vans: **£75m** (£75.0m; was £75.4m before 11 Nov), **£557 a van** (was £549),
    £0.31m a day.
  - All London vans: £100m (£99.5m). Extra diesel spend was £90m for all vans and £68m for
    business-kept vans.
  - Range £49-83m (one assumption at a time); £46m with all the cautious assumptions together.
  - Diesel was up 29.2p/L on average in real terms. Electricity was down 0.97p/kWh, of which -£4.2m
    rests on the estimated Q3-Q4 price.
- **Line (13 Nov 2026, user: lead with the robust figures, diesel hit and electric saving):** "Since the
  oil shock began (2 March to 1 November 2026), London's diesel vans have paid about £90m more for fuel
  than a year earlier, £68m of it by London's businesses. Had those businesses run electric vans charged
  on a business electricity tariff, they would have been about £75m better off: about £557 per van."
  - **Why "better off", not "avoided £75m of the extra costs" (the 3 Nov wording):** £75m is MORE than
    the businesses' £68m diesel rise, because business electricity got slightly cheaper. So "avoided
    £75m of the extra costs" was loose.
  - **How robust:**
    - The diesel figures rest on measured weekly pump prices. The new diesel-only tests (Sensitivity
      D1-D5: pre-shock baseline, volume as published, net calorific value, prices of the day) give
      £89-96m for all vans and £67-72m for businesses. Every test except prices of the day is above
      the central figure.
    - The electric figure is £49-83m changing one assumption at a time, and at least £46m with every
      cautious assumption together.
  - **Extra diesel per business van:** £503 (Workings C25).
  - **Where it shows:** Step_by_step now opens with "The figures to quote" (rows A-D), and Read_me B6/B7
    use the new wording. 44 checks.
- **Work-use case (added 6 Nov, user's call after Clean Cities said 75% may be too low):** about **91%**
  of London van miles are work driving once vans kept by individuals but mainly used for work count,
  which gives **~£90m** (£91m before 11 Nov). It is an alternative to the £75m, not added to it (Workings
  B4/B5, C23-C24; Data_VanUse tab).
  - **Correction (6 Nov):** the Van Survey counts **sole traders as business-kept** ("registered to
    an individual (private) or to a sole trader, partnership, or company (business)", main report p5),
    so they are already in the 75%. Earlier wording here, in the workbook and in the original build
    said privately kept vans include sole traders; that was wrong and is now fixed. The numbers are unchanged.
  - Privately kept London vans: 66% of their miles are work. Business-kept vans: 99%.
  - Method: London shares of vans by main use (VAN0404) x GB average miles per use (VAN0211). This is a
    T&E estimate; 31% of respondents gave no single main use.
  - The DfT licensing table Clean Cities linked (VEH0105, Jun 2026) points LOWER, not higher: 53% of
    London vans are company-registered (68% weighted by miles). DVLA counts vans registered in a
    person's own name (as sole traders' often are) as private, and a van's registered postcode isn't
    where it's driven. Not used.
  - The Van Survey (fieldwork Apr 2019 - Mar 2020, published 2021) is still the latest; there is no
    newer source on what vans are used for.
- For the old window (to 5 Oct) it gives £66.3m, against £66.2m in the original. The difference
  is the CPI reference month (now Sep).
- **One fix vs the original:** the pre-shock sensitivity now uprates the February pre-shock price
  with February CPI. The original used March, because 2 Mar minus 1 day is still March. That
  sensitivity moves up about £3m; the headline is unaffected.

**Standalone.** Sources are DESNZ, DfT and ONS. Nothing comes from the Dataforce dashboard,
and it is not covered by `audit_dashboard.py`.

**Not the same method as `UK_Diesel_Premium.xlsx`.** No London fuel-sales series exists, so
volumes come from DESNZ's local-authority road fuel model, not HMRC clearances. The premium
is price-only: this year's litres times the price change. Quote the two workbooks side by
side only with that said.

**2026 only.** The first build (12 Oct 2026) also covered the 2022 shock. The user narrowed
it to 2026 the same day. Why 2022 was fragile is in the changelog.

## Headline (built 12 Oct 2026, window w/c 2 Mar – 5 Oct 2026, 32 weeks)

All figures are in 2026 prices (CPI, Aug 2026) and exclude VAT. Businesses reclaim VAT.

| | |
|---|---|
| Diesel used by London's vans | 280m L |
| Average diesel rise vs a year earlier (real) | 28.0p/L |
| Average electricity rise, depot (QEP Small band) | −1.0p/kWh |
| **Extra diesel spend, all London vans** | **£79m** |
| Extra electricity cost had they been electric | −£9m (electricity slightly cheaper) |
| **Net saving had they been electric, all vans** | **£88m** |
| **Net saving, business-kept vans (75.4%)** | **£66m** |
| Per average London business van | £482 |
| Per day, business-kept vans | £0.30m |
| Business-kept, pre-shock baseline | £76m |
| Business-kept, money of the day | £66m |
| Fuel-bill gap, business-kept vans (context only) | £115m |

**Suggested line:** "If London's businesses had run electric vans charged on a business
electricity tariff, they would have saved about £66m on fuel since the oil shock began in
March, about £480 a van."

**Range (business-kept vans):**
- Changing any one assumption keeps the figure between **£41m and £76m**. The lowest single
  case is all charging at public rapid chargers.
- All the pessimistic assumptions at once give **£39m**: the lower baseline, all public
  charging, and 15% more electricity.

## Method

1. **Diesel volumes.** DESNZ *Sub-national road transport fuel consumption 2005–2024*,
   "Diesel LGV total" (ktoe) summed over London's 33 boroughs. The sum matches DESNZ's own
   Inner + Outer London totals exactly.
   - DESNZ removes electric van-km before it calculates fuel (methodology p10).
   - Fuel use is modelled with speed-dependent COPERT 5.8 curves, with London split into
     Central, Inner and Outer.
   - The figures include the biodiesel blend, which is correct because fleets pay for
     blended litres.
2. **ktoe → litres.** Litres = ktoe × 1,000 × 41.868 GJ ÷ white-diesel gross CV (GJ/t) ×
   litres per tonne, using DUKES A.1 and A.3 (2026 uses 2025).
   - The gross basis is the DUKES energy convention. It reconciles with ECUK (step 9); a net
     basis would be about 9% out.
3. **Scaling to DUKES.** DESNZ's local figures are *not* normalised to fuel sales
   (methodology p5). Its national bottom-up diesel estimate is 6.9% above DUKES (2024), so
   London's litres are divided by 1.069.
4. **2025–26 roll-forward (ESTIMATE).** DESNZ's latest year is 2024. For later years:
   2024 ktoe × the ratio of diesel van-km.
   - Diesel van-km = DfT London LGV traffic × diesel share of van-km.
   - The diesel share is 1 − electric share − petrol share.
   - The electric share is DESNZ's 2.94% of LGV van-km in 2024, scaled by the UK BEV share of
     licensed LGVs (VEH1103a). The petrol share uses the fleet share.
   - 2026 traffic is held at the 2025 level.
   - Result: 456m L a year in 2026, with a 4.6% electric share of van-km.
5. **Weekly spread.** Annual figures are spread evenly over the days of the year. There is no
   seasonal profile.
6. **Diesel price.** DESNZ weekly UK pump price ÷ (1 + VAT): ex-VAT but including duty. Duty
   was 52.95p throughout.
   - The baseline is the same week 364 days earlier, uprated by CPI (same month a year
     earlier), as in T&E's EU briefing.
   - Extra spend = litres × rise, uprated to 2026 prices.
   - A London pump premium or fleet-card discount cancels out in the rise.
7. **Electric counterfactual.** The same diesel van-km, run electric:
   - Consumption is 0.32519 kWh/km (DESNZ GHG factors 2026, average BEV van up to 3.5t).
   - The price is DESNZ QEP 3.4.2 non-domestic electricity, including CCL and excluding VAT.
     The central case is the **Small** band (20–499 MWh a year, roughly a depot charging a
     few to a few dozen vans at about 7,000–8,000 kWh per van a year).
   - Year on year means the same quarter a year earlier, uprated by CPI.
   - **2026 Q3–Q4 are not published yet** (next QEP 17 Dec 2026). They use the latest
     published real year-on-year change (Q2 2026, −0.86p). This is an estimate, worth −£3.5m.
   - Public rapid charging sensitivity: Zapmap 79p/kWh in Sep 2026 (PAYG, including VAT),
     about 4% above Sep 2025. That gives a rise of 2.53p and a level of 65.83p, both ex-VAT.
8. **"Companies".** The business-kept share of London van mileage is **75.4%** (DfT Van
   Survey 2019–20, VAN0411, London keepers, unknowns excluded).
   - Business-kept = kept by a company, partnership or sole trader; privately kept = kept by an
     individual (report p5). (This line wrongly said sole traders were private until 6 Nov 2026.)
   - The per-van figure uses the London business-kept average of 15,884 miles a year.
9. **Cross-checks** (`Crosscheck` sheet):
   - **ECUK, 2023:** DESNZ sub-national UK diesel LGV, fossil part, scaled to DUKES = 5,627 kt,
     against ECUK's 5,486 kt (+2.6%).
   - **Mileage route:** DfT diesel van-km × 9.95 L/100km comes within about 1.5% of the
     central litres for 2021–24.

## Assumptions to state when quoting

- **Price-only.** It uses this year's litres × the price change.
- **Energy only.** No charger or vehicle costs. The fuel-bill gap is context, not a
  total-cost-of-ownership figure.
- **Volumes.** The 2026 volumes are rolled forward from DESNZ's 2024 figures (an estimate).
- **Electricity.** The Q3–Q4 electricity price is estimated.
- **Window.** It runs to the latest DESNZ week (`Params` C9). Say "since March" or "so far".

## Rules

- **Wording.** Say "business-kept vans" or "London's businesses", and "charged on a business
  tariff".
- **Estimates.** The estimated parts have the same standing as `Annual_Trends` §2.
- **Never mix** with Dataforce figures, or with the HMRC-based diesel premium, without stating
  the different basis.
- **Window controls.** There is one window control (`Params` C8–C9). After any change,
  rebuild and then check.

## Updating

- **New DESNZ weekly prices or ONS CPI:** replace the files in `data/london_vans/`, rebuild,
  check. The window end defaults to the latest week.
- **New QEP (17 Dec 2026):** replaces the estimated Q3 price.
- **DESNZ sub-national 2005–2025 (about Jun 2027):** add the year to `SUBNAT_YEARS`.

## Changelog

- 2026-10-12. Built, first covering both the 2022 and 2026 shocks.
  - **2022 was dropped the same day at the user's request.** It was fragile: electricity rose
    too, because 2022 was also a gas shock.
  - In 2022 the business-kept saving was £36m on a Small-band depot tariff, but only £10m–£53m
    across tariff bands, and negative if vans charged at public rapid chargers (RAC PAYG
    prices rose about 70% in 2022).
  - 2026 figures were unchanged by the narrowing.
