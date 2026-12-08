# Fuel price tracker redesign: ideas log

**LAUNCHED 11 Nov 2026** ("deploy the dashboard as is"): the story design is now the live tracker (artifact
version 14 + public Netlify site), built weekly by build_fuel_price_tracker.py. The "Open before launch" and
"Must be confirmed" items below were NOT done first and are still open.

## Release plan (team review, 11 Nov 2026: "multiple releases is good")

**Release 1** (built 11 Nov, waiting for the user's yes to go live). Page order: ticker, three big facts in one
compact row, price story, running total, Land's End map, your area, embed box + sources fold-out. Changes:
- "Unleaded" is now "Petrol" everywhere.
- The three full-screen fact cards became one row straight after the ticker (review: "overkill").
- The running total moved up to follow the price story.
- The three-lane race became a MAP: three cars leave Land's End for John o' Groats on £10 / £20 / £50
  (scripts/lejog_route.py: 837 miles, fastest main-road route; waypoints hand-kept, places approximate). A car
  whose money outlasts the road turns round at John o' Groats (the BEV's "victory lap", user's idea).
- Taken out and parked in scripts/_parked/: the checkout, "Your car" (review: niche, data geeky), "Explore the
  data" (review: lets us steer what people talk about for now), the old race lanes.
- The widget carries the T&E mark in its corner; the embed box is its own section.
- The real T&E logo (file supplied by the user) replaces the text-built mark everywhere, including the saved images.
- Fact cards restyled as tickets (line drawing, chip, tear-off stub with Save as image + logo).
- The map states it is about money, not range: not one tank or one charge (user: people must not read it as one charge).
- 11 Nov, later: the animated race was DROPPED (user: it still looked like how far you can drive on one tank, even
  with a disclaimer). Replaced by a STATIC CHAIN, "What does £X of fuel buy?": for petrol, diesel and BEV,
  £X = days/weeks/months of commuting by car = miles = the same distance as Land's End to near X, with a static
  map (lines from Land's End along the route). Steps reveal once on first view; amounts update instantly.
  Commuting = DfT NTS0409 2025, car or van driver: 658 miles over 62 commuting trips a year = 10.6 miles a trip;
  2 trips x 20 working days a month (assumed) = 425 miles a month. Race code parked in scripts/_parked/.

**Release 2** (about two weeks later): the spending comparison comes back, rebuilt on ONS household spending
(food and drink, housing, mortgage): big-ticket and realistic, not the shop shelf.

**Later**: car type picker ("Your car"); Explore the data.

Saved 10 Nov 2026 from the redesign session. Nothing here is live. The current mockup is
`Tracker_Story_Mockup.html` (story, then tools); `Tracker_Slim_Mockup.html` is the earlier version.
Build both with `uv run python scripts/build_tracker_slim_mockup.py`.

## Built into Tracker_Story_Mockup.html on 10 Nov (not live)

7,000 miles basis; tank size per car type; supermarket checkout; explore the data (chart builder, council
table, downloads) with a Data button in the header; embeddable widget (the page with ?widget=COUNCILCODE);
link-preview image og_preview.png (the page with ?card=1, rendered by headless Edge in the build); road
journey strip in the header; receipt-style share cards; sound switch (off by default); stat screens that
slide over each other; paper grain; footer. Still Figtree, and the logo is the text-built mark: swap in the
real T&E UK logo file and Effra when comms supply them. Tank sizes are from memory: re-check.

## Agreed (original list)

- **Tank size per car type**: each of the nine car types gets its own tank (hand-kept, sourced from the
  example models' spec pages), so the receipt's fill-up changes with the car.
- **7,000 miles a year** for every per-car figure on the new page, as in the fact sheet. At the week of
  9 Nov prices: BEV saving about £893 a year (£17 a week) on the Ofgem cap; extra year of petrol about £316.
  The live tracker and workbooks stay on 10,000 km unless the user says otherwise (open).
- **Supermarket checkout** replaces "what else could it buy": items ride a till belt, you drag them to the
  scanner, the till receipt prints until the money runs out.
- **Explore the data** section, with a **shortcut in the header** for journalists and researchers:
  chart builder (measure, fuel, date range), council table (all areas, sortable), downloads
  (spreadsheet file, image), "embed this chart" snippet.
- **Local news widget**: small embeddable live ticker plus one council's figures.

## Liked or shortlisted, not yet decided

- **Stop the pump**: hit stop at exactly £20; shows how many fewer litres £20 buys than a year ago.
- **Your shock bill**: enter miles and car, get "you have paid £X extra since 2 March" as a share card.
- **Tell your MP**: postcode finds the MP, opens a pre-written email with the area's figures. Needs an
  outside MP lookup and T&E sign-off on the wording.
- **Guess first**: reader draws where they think diesel went before the chart reveals it.
- **Time machine**: drag to any week since 2024 and the page re-prices.
- **ZEV mandate target slider** (80% to 60%): uses the DVLA scenario numbers from the ZEV project, a
  different source, so it needs its own labelled panel.

## Second brainstorm (10 Nov)

- **EV tariff switch**: home charging on the Ofgem cap or on an overnight EV tariff. On the cap the saving
  is about £893 a year at 7,000 miles; an overnight tariff would take it past £1,000. Needs a sourced rate.
- **£50 across Britain**: a map showing how far £50 gets each car from a chosen start.
- **Fuel stripes**: every week since 2024 as one coloured stripe, as a shareable image.
- **Where your fill-up goes**: the tank fills in layers (fuel, duty, VAT), plus the extra VAT collected
  since 2 March. The VAT figure needs its own check before use.
- **Your commute**: commute miles in, daily cost petrol against BEV out.
- **Higher or lower quiz**: five quick questions on prices, score to share.
- **Prices near you**: cheapest and dearest stations near a postcode. Needs station-level price data from
  outside the tracker.

## Third brainstorm (10 Nov)

Play
- **Set your own price**: the forecourt sign becomes editable; type any pump price and the whole page re-prices.
- **Hold to pump**: press and hold a pump handle; litres and pounds run at this week's price beside last year's.
- **Road trip**: pick two UK cities from a set list; trip cost for petrol, diesel, BEV at home, BEV on rapid chargers. Needs a table of road distances.

Personal
- **Petrol payday**: a month calendar showing the day last year's fuel budget runs out at this week's prices.
- **Two-car household**: add a second car and see the household total.
- **Hours worked for a tank**: needs median pay (ONS), a new source.

Advocacy
- **Local story generator**: pick a council, get a ready-written paragraph and share card with its figures, for local reporters and councillors. Pairs with the news widget.
- **Council scorecard**: one printable page per council.
- **Reader counter**: how many people have checked their area. Needs a small store on Netlify.
- **UK against Europe**: this week's pump price beside other countries. Needs the EU weekly oil bulletin, a new source.

Look and feel
- **Road journey**: the header car drives through changing scenery as you scroll (forecourt, motorway, home charger).
- **Receipt-style share cards**: every saved image looks like a till ticket.
- **Sound switch**: optional pump click and till beep, off by default.

## Open before launch

- Everyday prices on the page (food £33.63 a person a week, TV licence £180) came from search results:
  check against Defra Family Food and DCMS before use.
- Council ranking: all cars as registered puts fleet hubs (Westminster 57.9%) on top.
- Postcode lookup sends the postcode to postcodes.io; untested inside the Claude artifact.
- "Save as image" and phone-sized screens are untested.

## Changes on 10 Nov, second pass (user's review)

Removed: the header journey strip, the sound switch, the public rapid charger lane in the race.
Changed: tank slider stops at each car's own tank size; explorer chart has hover read-outs and a label at
the end of each line; the widget is the tracker alone by default (council optional) and larger; the checkout
budget is a year's BEV saving on an overnight tariff (about £1,336) with 14 items.

Must be confirmed before launch (all hand-kept in scripts/build_tracker_slim_mockup.py):
- overnight BEV tariff of 7p per kWh (comparison sites quote 5.5p to 8p; not from a supplier's page);
- checkout prices other than the pint (ONS, Jan 2025), food shop (Defra) and TV licence (DCMS);
- the nine tank sizes.

## BEV saving basis = the briefing's (user, 10 Nov)

"Weakening the ZEV mandate will hit household budgets" (T&E UK briefing, Nov 2026). Weekly fuel bill at
7,000 miles a year / 52; BEV charged 80% at home overnight at 10p per kWh (4 miles per kWh) and 20% on public
chargers at the tracker's slow/fast price (17.7p a mile, Zapmap). Week of 9 Nov: petrol £1,497 a year, BEV
£388, saving £1,109 a year = £21 a week (week of 2 Nov, as in the briefing: £1,127, £22). This replaces the
Ofgem-cap figure (£893) and the 7p tariff everywhere on the story mockup (stat screen, checkout budget, race,
receipt, council area, widget). Other car types scale the home figure by their own electricity use.
Open: home charging uses 4 miles per kWh, public charging uses the tracker's 3.05 miles per kWh. With 3.05
for both the saving is £1,066 a year (£20.50 a week).
The briefing's "about £300 more for a year of petrol" matches the tracker at 10,000 km (£299, week of 2 Nov);
at 7,000 miles the page shows £316 (week of 9 Nov).

## Third pass, 10 Nov (user's review)

Scrolly: caption 3 now says why prices dipped and rose ("pump prices follow crude oil; oil eased in early
summer, climbed again from August"). The reason oil moved is NOT sourced: the team should confirm or rewrite
that sentence. Caption 4 and its arrow show the petrol gap (36.1p), not diesel.
Checkout: no moving belt; a shelf of 14 items with plus and minus, a live till receipt, "Fill my basket for
me" and "Empty the basket". Explore: chart builder removed; "Explore council savings" table with sort arrows,
rank and share bars; header button reads "Explore the data".
