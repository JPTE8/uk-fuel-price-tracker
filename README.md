# UK fuel price tracker

T&E UK's self-updating tracker of UK petrol and diesel pump prices and what the 2026 oil shock has cost road users.
Live: https://ukfuelpricetracker.netlify.app

- `scripts/build_fuel_price_tracker.py`: the build (loads DESNZ, HMRC, ONS CPI, DUKES, GHG factors; computes every figure; fills the page template)
- `scripts/fuel_price_tracker_template.html`: the page
- `scripts/check_fuel_price_tracker.py`: independent checks (79)
- `scripts/deploy_fuel_price_tracker.py`: Netlify deploy (needs T&E's Netlify team access)
- `dashboards/fuel_price_tracker/`: built page, artifact copy, Netlify site (page function, Tuesday update, `/tracker.js` endpoint)
- `fuel_prices/`: diesel, petrol and findings workbooks, London vans, council fuel costs
- `data/`: inputs. Raw DfT/HMRC `.ods` downloads are not stored here (see `.gitignore`); the CSV extracts the build reads are.

```
uv run --with openpyxl python scripts/build_fuel_price_tracker.py
cd dashboards/fuel_price_tracker/netlify && npm ci && cd ../../..
uv run --with openpyxl python scripts/check_fuel_price_tracker.py
```

Full method, sources and rules: `dashboards/fuel_price_tracker/README.md` and `.claude/CLAUDE.md`.
These figures are DESNZ / HMRC / ONS based: never put them next to Dataforce or New AutoMotive figures.
