"""Export the dashboard as tidy front-end files for colleagues (user's request, 2026-11-12).

Splits the page template into index.html + css/styles.css + js/app.js, and writes the data the build
would have injected into separate files under data/. Opens by double-clicking index.html (no server).

    uv run --with openpyxl python scripts/build_fuel_price_tracker.py   # first, so the data is current
    uv run python scripts/export_dashboard_code.py

Writes share/UK_Fuel_Price_Tracker_dashboard/ and share/UK_Fuel_Price_Tracker_dashboard.zip.
"""
import base64
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
import build_fuel_price_tracker as B  # noqa: E402
import la_map_payload  # noqa: E402
import lejog_route  # noqa: E402

OUT = ROOT / "share" / "UK_Fuel_Price_Tracker_dashboard"
tpl = B.TEMPLATE.read_text(encoding="utf-8")
built = (B.OUT / "UK_Fuel_Price_Tracker.html").read_text(encoding="utf-8")

# the weekly figures exactly as the current build put them in the page
m = re.search(r"const D = (\{.*?\});\n", built, re.S)
assert m, "run build_fuel_price_tracker.py first"
data = json.loads(m.group(1))
la = la_map_payload.payload()
extra = dict(B.STORY_EXTRA, route=lejog_route.route(la["proj"]))
logo = "data:image/png;base64," + base64.b64encode((B.OUT / "assets" / "te_logo.png").read_bytes()).decode()
week = data["prices"]["latest"]


def cut(a, b):
    i, j = tpl.index(a), tpl.index(b)
    return tpl[i + len(a):j]


css = cut("<style>\n", "</style>")
body = cut("<body>\n", "<script>\n")
js = cut("<script>\n", "</script>")
head = tpl[tpl.index("<head>\n") + 7:tpl.index("<style>")]

for a, b in (("const D = /*__DATA__*/;", "const D = window.TRACKER_DATA;   /* data/tracker.js */"),
             ("const LA = /*__LA__*/, X = /*__EXTRA__*/;", "const LA = window.TRACKER_COUNCILS, X = window.TRACKER_EXTRA;   /* data/councils.js, data/extra.js */"),
             ('const LOGO = "/*__LOGO__*/";', "const LOGO = window.TRACKER_LOGO;   /* data/logo.js */")):
    assert js.count(a) == 1, a
    js = js.replace(a, b)
assert "/*__" not in js + css + body

if OUT.exists():
    shutil.rmtree(OUT)
(OUT / "css").mkdir(parents=True)
(OUT / "js").mkdir()
(OUT / "data").mkdir()
(OUT / "assets").mkdir()

w = lambda p, s: (OUT / p).write_text(s, encoding="utf-8", newline="\n")  # noqa: E731
w("index.html", "<!doctype html>\n<html lang=\"en\">\n<head>\n" + head
  + '<link rel="stylesheet" href="css/styles.css">\n</head>\n<body>\n' + body
  + '<script src="data/tracker.js"></script>\n<script src="data/councils.js"></script>\n'
  + '<script src="data/extra.js"></script>\n<script src="data/logo.js"></script>\n<script src="js/app.js"></script>\n</body>\n</html>\n')
w("css/styles.css", "/* UK fuel price tracker: styles. T&E palette only (see :root). */\n\n" + css)
w("js/app.js", "/* UK fuel price tracker: the page's behaviour. Reads the four data files loaded before it.\n"
  "   main() draws the full page; small() draws the embeddable widget (?widget=CODE) and the link-preview card (?card=1). */\n\n" + js)


def jsdata(name, var, obj, note):
    w(f"data/{name}", f"/* {note} */\nwindow.{var} = " + json.dumps(obj, ensure_ascii=False, indent=1) + ";\n")


jsdata("tracker.js", "TRACKER_DATA", data, f"Weekly figures, week of {week}: prices, extra cost, per-car costs. Written by the weekly build (scripts/build_fuel_price_tracker.py).")
jsdata("extra.js", "TRACKER_EXTRA", extra, "Hand-kept inputs (BEV charging basis, commuting basis, public URL) and the Land's End to John o' Groats route.")
w("data/councils.js", "/* Councils: [code, name, country, private cars, private BEVs, map outline, all cars, all BEVs], DfT VEH0105/VEH0142 2026 Q2;\n"
  "   outlines from ONS council boundaries, pre-projected to the map's coordinates. */\nwindow.TRACKER_COUNCILS = "
  + json.dumps(la, ensure_ascii=False, separators=(",", ":")) + ";\n")
w("data/logo.js", "/* The T&E logo as a data URI (used on the page and drawn into 'Save as image'). File: assets/te_logo.png */\n"
  f'window.TRACKER_LOGO = "{logo}";\n')
shutil.copy(B.OUT / "assets" / "te_logo.png", OUT / "assets" / "te_logo.png")

(OUT / "embed").mkdir()
URL = extra["public_url"]
w("embed/embed_snippets.md", f"""# Embedding the tracker on another website

The widget is the same page in a compact mode, chosen by the address: `?widget=` or `?widget=COUNCILCODE`.
You embed it with a normal iframe pointing at the public site ({URL}); nothing else is needed.
It updates itself every Tuesday.

## Tracker only (live running total, petrol and diesel prices, T&E logo): height 370

```html
<iframe src="{URL}?widget=" title="T&E UK fuel price tracker"
  style="width:100%;max-width:600px;height:370px;border:0;border-radius:16px" loading="lazy"></iframe>
```

## With one council's line (BEV share and saving if every car switched): height 465

Replace `E08000010` (Wigan) with the council's ONS code. All codes are the first column of `data/councils.js`.

```html
<iframe src="{URL}?widget=E08000010" title="T&E UK fuel price tracker"
  style="width:100%;max-width:600px;height:465px;border:0;border-radius:16px" loading="lazy"></iframe>
```

## Where this is in the code

- The embed box on the page: `index.html` (section `id="embed"`, with `wgFrame` for the preview).
- The snippet builder, the council dropdown and the copy button: `js/app.js`, block "the embeddable widget"
  (it fills the `wgCode` box with the iframe above and picks height 370 or 465).
- The widget itself: `small("widget")` at the bottom of `js/app.js`, called when the address contains `?widget=`.
- Nothing blocks framing, so it works on any site. A site with a strict content-security policy must allow
  framing {URL}.

`example.html` in this folder is a minimal page with both widgets embedded.
""")
w("embed/example.html", f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>Embed example: T&E UK fuel price tracker</title>
<style>body{{font-family:system-ui,sans-serif;max-width:640px;margin:32px auto;padding:0 16px}}h2{{margin-top:36px}}</style></head>
<body>
<h1>Embed example</h1>
<h2>Tracker only</h2>
<iframe src="{URL}?widget=" title="T&E UK fuel price tracker" style="width:100%;max-width:600px;height:370px;border:0;border-radius:16px" loading="lazy"></iframe>
<h2>With a council (Wigan)</h2>
<iframe src="{URL}?widget=E08000010" title="T&E UK fuel price tracker" style="width:100%;max-width:600px;height:465px;border:0;border-radius:16px" loading="lazy"></iframe>
</body></html>
""")

w("README.md", f"""# UK fuel price tracker: dashboard code

The front end of T&E UK's fuel price tracker (live at https://ukfuelpricetracker.netlify.app), as plain
HTML, CSS and JavaScript. No build step and no libraries. Data snapshot: week of {week}.

**To view it:** double-click `index.html`. Fonts load from Google Fonts and the postcode search uses
postcodes.io, so those two need internet; everything else works offline.

## Files

```
index.html          page structure: header, ticker, fact cards, price story, running total,
                    "What does £X of fuel buy?", your area, embed box, footer
css/styles.css      all styling; colours are tokens on :root (T&E palette)
js/app.js           everything the page does; runs after the data files load
data/tracker.js     window.TRACKER_DATA: the weekly figures (prices, extra cost, per-car costs)
data/councils.js    window.TRACKER_COUNCILS: council car and BEV counts + map outlines
data/extra.js       window.TRACKER_EXTRA: hand-kept inputs (BEV charging, commuting) + the route
data/logo.js        window.TRACKER_LOGO: the T&E logo as a data URI (also in assets/te_logo.png)
embed/              how to embed the widget on another site: embed_snippets.md (copy-paste iframes) + example.html
```

## js/app.js in order

1. A short adapter reshapes the data for the page.
2. `main()` draws the full page, section by section; each block starts with a `/* ... */` comment:
   ticker (odometer), fact cards (with "Save as image", drawn on a canvas), price story (pinned chart with
   scrolling captions), the bill (running total chart), "What does £X buy" (chain + static map),
   your area (postcode search, gauge, top/bottom five), embed widget.
3. `small()` draws the embeddable widget (`index.html?widget=COUNCILCODE`) and the link-preview card
   (`index.html?card=1`).

All charts are hand-written SVG; there is no charting library.

## Where the numbers come from

The data files are written by T&E's weekly build (Python), which recomputes everything from DESNZ weekly
pump prices, HMRC fuel volumes (estimated after June 2026), ONS CPI, DESNZ fuel-use factors, DfT vehicle
and travel statistics and Zapmap charging prices. The live site updates every Tuesday; this folder is a
snapshot, so its figures will fall behind. Ask the tracker's owner for the build and method code.

House rules: these figures are DESNZ / HMRC / ONS based and must not be put next to Dataforce or New
AutoMotive figures; say BEV (not EV); chart colours from the T&E palette only.
""")

# ---- ready-to-upload set for self-hosting on T&E's file host (2026-11-12): fixed app.js (new name, because the host caches
# files for a year), widget.html (a bare, frameable page: T&E's own page sends X-Frame-Options SAMEORIGIN) and an extra.js
# whose public_url points at that widget page.
HOST = "https://uploads.transportenvironment.org/production/code/fuel-tracker/"
PAGE = "https://www.transportenvironment.org/te-united-kingdom/topics/cars/uk-fuel-price-tracker"
V = "v2"
(OUT / "for_TE_hosting").mkdir()
w(f"for_TE_hosting/app_{V}.js", (OUT / "js" / "app.js").read_text(encoding="utf-8"))
ex2 = dict(extra, public_url=HOST + "widget.html", page_url=PAGE)
w(f"for_TE_hosting/extra_{V}.js", "/* Hand-kept inputs + route. public_url = the widget page the embed code and preview use; page_url = the full tracker page. */\n"
  "window.TRACKER_EXTRA = " + json.dumps(ex2, ensure_ascii=False, indent=1) + ";\n")
w("for_TE_hosting/widget.html", f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">
<title>UK fuel price tracker widget</title><meta name="robots" content="noindex">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Figtree:ital,wght@0,400;0,500;0,600;0,700;0,800;0,900;1,900&family=Oswald:wght@500;600&display=swap">
<link rel="stylesheet" href="styles_f.css">
</head><body>
<!-- A bare page for the embeddable widget: no site header or footer, so other sites can frame it.
     Used as  widget.html?widget=  (tracker only) or  widget.html?widget=E08000010  (with a council).
     It loads the same files as the full tracker page. -->
<script src="tracker.js"></script>
<script src="councils.js"></script>
<script src="extra_{V}.js"></script>
<script src="logo.js"></script>
<script src="app_{V}.js"></script>
</body></html>
""")
w("for_TE_hosting/README.md", f"""# Fixing the embed on T&E's hosting

Upload these to `{HOST}` (the same folder as the other fuel-tracker files):

| File | What it is |
|---|---|
| `app_{V}.js` | the fixed app code (new name on purpose: the file host caches for a year) |
| `extra_{V}.js` | settings; `public_url` now points at `widget.html`, `page_url` at the tracker page |
| `widget.html` | a bare widget page that other sites are allowed to frame |

Then on the tracker page, change two lines so it loads the new files:

```html
<script src="{HOST}extra_{V}.js"></script>   <!-- was extra.js -->
<script src="{HOST}app_{V}.js"></script>     <!-- was app.js -->
```

Keep `tracker.js`, `councils.js`, `logo.js` and `styles_f.css` as they are.

## Why

- The preview under "Put the tracker on your site" was unstyled: the widget mode replaced the page body, which removed the
  stylesheet link (it sits inside the body on the CMS page). `app_{V}.js` keeps the styles.
- The page sent `X-Frame-Options: SAMEORIGIN`, so other sites could not iframe it. The embed code now points at `widget.html`, a
  bare page on the file host, so it can be embedded anywhere.
- The old embed code pointed at the Netlify test site; now it points at this hosting.

## Check

1. Open `{HOST}widget.html?widget=` in a browser: a dark widget with the T&E logo and running total.
2. Open the tracker page, hard-refresh: the preview under "Put the tracker on your site" shows the same widget; choosing a
   council changes it and makes it taller; "Copy embed code" gives an iframe whose src is `{HOST}widget.html?widget=...`.
3. Paste that iframe into any other web page: the widget shows.

If step 1 downloads the file or shows its source instead of a page, the file host is serving `.html` as plain text. Ask whoever
runs it to serve `widget.html` as `text/html`, or host it on a normal T&E page path instead.
""")

zp = OUT.with_suffix(".zip")
with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
    for p in sorted(OUT.rglob("*")):
        if p.is_file():
            z.write(p, (Path(OUT.name) / p.relative_to(OUT)).as_posix())
print(f"wrote {OUT.relative_to(ROOT)} (week of {week}) and {zp.name}, {zp.stat().st_size / 1024:.0f} KB")
