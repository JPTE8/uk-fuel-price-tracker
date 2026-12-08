"""Build UK_Diesel_Premium.xlsx: a UK recreation of T&E's EU briefing
"A continent squeezed" (23 Sep 2026), the year-on-year road-fuel premium since
the US/Israeli strikes on Iran.

Standalone. DESNZ / HMRC / ONS based, nothing from the Dataforce dashboard.

    python scripts/build_diesel_premium.py            # rebuild from data/diesel_premium/
    python scripts/build_diesel_premium.py --fetch    # list the latest source files, ask
                                                      # before each download, then rebuild
"""
import datetime as dt
import json
import os
import sys
import urllib.request

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.data_source import StrRef
from openpyxl.chart.text import Text as ChartText
from openpyxl.chart.title import Title
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "diesel_premium")
# The workbook and its notes live in fuel_prices/diesel_premium/ (adhoc/ until the 2026-11-06 reorganisation).
OUT = os.path.join(ROOT, "fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx")
STAGING = os.path.join(ROOT, "fuel_prices", "diesel_premium", "~staging_UK_Diesel_Premium.xlsx")

F_PRICES = "weekly_road_fuel_prices_2018-2026.csv"
F_CPI = "ons_cpi_d7bt.csv"
F_DUKES = "DUKES_3.2.xlsx"
F_PARC = "veh9901.ods"
F_PARC_AGG = "veh9901_diesel_agg.csv"
F_PARC_META = "veh9901_meta.json"
F_FETCHLOG = "fetch_log.json"

# Window defaults. T&E: crisis 02.03.2026-06.09.2026 vs 03.03.2025-07.09.2025.
START = dt.date(2026, 3, 2)
DEFAULT_END = dt.date(2026, 9, 14)   # start of the last complete week at build time
BASELINE_OFFSET = 364                # same weekday, one year earlier

# ================================================================ fetch
GOVUK_API = "https://www.gov.uk/api/content/government/statistics/"
ONS_CSV = "https://www.ons.gov.uk/generator?format=csv&uri="
SOURCES = [
    # (local name, how to find it)
    (F_PRICES, ("govuk", "weekly-road-fuel-prices", lambda a: a["url"].lower().endswith(".csv")
                and "2018" in (a.get("title", "") + a["url"]))),
    ("HMRC_OILS", ("govuk", "hydrocarbon-oils-bulletin", lambda a: a["url"].lower().endswith(".ods")
                   and "oils_tab" in a["url"].lower())),
    (F_CPI, ("direct", ONS_CSV + "/economy/inflationandpriceindices/timeseries/d7bt/mm23")),
    (F_DUKES, ("govuk", "petroleum-chapter-3-digest-of-united-kingdom-energy-statistics-dukes",
               lambda a: a["url"].endswith("DUKES_3.2.xlsx"))),
]


def _get(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (T&E analysis)"})
    with urllib.request.urlopen(req, timeout=60) as r:
        return r.read()


def fetch():
    """Find each source's current file, say what and how big, and download only on a yes."""
    os.makedirs(DATA, exist_ok=True)
    log_path = os.path.join(DATA, F_FETCHLOG)
    log = json.load(open(log_path)) if os.path.exists(log_path) else {}
    for local, (kind, spec, *rest) in SOURCES:
        if kind == "govuk":
            meta = json.loads(_get(GOVUK_API + spec))
            atts = [a for a in meta.get("details", {}).get("attachments", []) if rest[0](a)]
            if not atts:
                print(f"  ! no matching attachment on {spec}; skipped")
                continue
            a = atts[0]
            url, size = a["url"], a.get("file_size")
            name = local if local != "HMRC_OILS" else os.path.basename(url)
        else:
            url, size, name = spec, None, local
        size_txt = f"{size / 1024:,.0f} KB" if size else "size not given (small CSV)"
        ans = input(f"Download {name}\n  from {url}\n  {size_txt}  [y/N] ").strip().lower()
        if ans != "y":
            print("  skipped")
            continue
        blob = _get(url)
        with open(os.path.join(DATA, name), "wb") as f:
            f.write(blob)
        log[name] = {"url": url, "fetched": dt.date.today().isoformat(), "bytes": len(blob)}
        print(f"  saved {len(blob):,} bytes")
    json.dump(log, open(log_path, "w"), indent=2)


# ================================================================ load
def load_prices():
    p = pd.read_csv(os.path.join(DATA, F_PRICES), encoding="utf-8-sig")
    p.columns = ["Date", "ULSP_pump", "ULSD_pump", "ULSP_duty", "ULSD_duty", "ULSP_vat", "ULSD_vat"]
    p["Date"] = pd.to_datetime(p["Date"], dayfirst=True).dt.date
    return p[p["Date"] >= dt.date(2024, 1, 1)].sort_values("Date").reset_index(drop=True)


def hmrc_file():
    odss = sorted(f for f in os.listdir(DATA) if f.lower().startswith("oils_tab") and f.endswith(".ods"))
    if not odss:
        sys.exit("No HMRC Oils_Tab_*.ods in data/diesel_premium/")
    return odss[-1] if len(odss) == 1 else max(odss, key=lambda f: os.path.getmtime(os.path.join(DATA, f)))


def load_hmrc():
    """Table 2c, by calendar month, million litres. 'Diesel' and 'Unleaded petrol' are
    the fossil volumes; biodiesel and bioethanol sit in their own columns and are left
    out, as T&E left biofuels out of its volumes."""
    df = pd.read_excel(os.path.join(DATA, hmrc_file()), sheet_name="Table_2_quantities",
                       engine="odf", header=None)
    hdr = df.index[df[0].astype(str).str.startswith("Table 2c")][0]
    cols = [str(c) for c in df.iloc[hdr].tolist()]
    c_diesel = cols.index("Diesel (million litres)")
    c_petrol = cols.index("Unleaded petrol (million litres)")
    rows = {}
    for _, r in df.iloc[hdr + 1:].iterrows():
        lab = str(r[0]).replace("[provisional]", "").strip()
        try:
            m = dt.datetime.strptime(lab, "%B %Y").date()
        except ValueError:
            continue
        rows[m] = (float(r[c_diesel]), float(r[c_petrol]), "[provisional]" in str(r[0]))
    return rows


def load_dukes():
    """DUKES Table 3.2, latest year: white (full-duty) diesel and petrol, thousand
    tonnes, road use against total demand. The UK counterpart of T&E's 'road is 77%
    of EU diesel and gas oil'."""
    x = pd.ExcelFile(os.path.join(DATA, F_DUKES))
    yr = max(int(n) for n in x.sheet_names if n.isdigit())
    df = x.parse(str(yr), header=None)
    cols = [str(c).split("\n")[0].strip() for c in df.iloc[3].tolist()]
    c_wd, c_p = cols.index("White diesel"), cols.index("Petrol")
    lab = df[0].astype(str).str.strip()
    row = lambda name: df.index[lab == name][0]
    rd, td, fc = row("Road"), row("Total demand"), row("Final consumption")
    return {"year": yr, "wd_road": float(df.iloc[rd, c_wd]), "wd_total": float(df.iloc[td, c_wd]),
            "wd_final": float(df.iloc[fc, c_wd]), "p_road": float(df.iloc[rd, c_p]),
            "p_total": float(df.iloc[td, c_p])}


def load_parc():
    """VEH9901 diesel cars and vans by CO2 band, year of first registration and
    keepership, summed over local authorities. Reading the 15 MB ODS takes ~10
    minutes, so the aggregate is cached next to it and rebuilt only when the ODS
    is newer."""
    agg, src, meta = (os.path.join(DATA, f) for f in (F_PARC_AGG, F_PARC, F_PARC_META))
    if not os.path.exists(agg) or (os.path.exists(src) and os.path.getmtime(src) > os.path.getmtime(agg)):
        print("  aggregating VEH9901 (slow: ~10 min for the 15 MB ODS)...")
        sheets = pd.read_excel(src, engine="odf", sheet_name=["Cover_sheet", "VEH9901"], header=None)
        cov = sheets["Cover_sheet"][0].astype(str).tolist()
        df = sheets["VEH9901"]
        df.columns = df.iloc[4]
        df = df.iloc[5:]
        df["Number"] = pd.to_numeric(df["Number"])
        d = df[df["Fuel"] == "Diesel"]
        (d.groupby(["BodyType", "CO2_Band", "YearFirstReg", "Keepership"], as_index=False)["Number"].sum()
         .to_csv(agg, index=False))
        json.dump({"coverage": cov[cov.index("Coverage") + 1],
                   "updated": next(c for c in cov if c.startswith("Last updated"))}, open(meta, "w"))
    m = json.load(open(meta)) if os.path.exists(meta) else {"coverage": "?", "updated": "?"}
    return pd.read_csv(agg), m


def load_ons(fname):
    out = {}
    for line in open(os.path.join(DATA, fname), encoding="utf-8-sig"):
        parts = [x.strip('"\n') for x in line.split('","')]
        if len(parts) != 2:
            continue
        try:
            m = dt.datetime.strptime(parts[0].title(), "%Y %b").date()
        except ValueError:
            continue
        out[m] = float(parts[1])
    return out


def ons_release(fname):
    for line in open(os.path.join(DATA, fname), encoding="utf-8-sig"):
        if line.startswith('"Release date"'):
            return line.split(",")[1].strip('"\n')
    return "?"


def month_add(m, k):
    y, mo = divmod(m.month - 1 + k, 12)
    return dt.date(m.year + y, mo + 1, 1)


# ================================================================ styling
INK, INK_2, INK_MUTED, PANEL, RULE, ACCENT = "1A1A19", "52514E", "8A8983", "F4F4F1", "DCDCD6", "0B4F6C"
VIOLET, VIOLET_LIGHT, YELLOW = "4A3AA7", "B7AEE6", "EDA100"

F_TITLE = Font(name="Calibri", size=20, bold=True, color=INK)
F_SUB = Font(name="Calibri", size=10, color=INK_2)
F_H1 = Font(name="Calibri", size=13, bold=True, color=INK)
F_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_BODY = Font(name="Calibri", size=10, color=INK)
F_BOLD = Font(name="Calibri", size=10, bold=True, color=INK)
F_NOTE = Font(name="Calibri", size=9, italic=True, color=INK_MUTED)
F_KPI = Font(name="Calibri", size=22, bold=True, color=ACCENT)
F_KPILB = Font(name="Calibri", size=9, bold=True, color=INK_2)
F_INPUT = Font(name="Calibri", size=10, bold=True, color="0000CC")
F_WARN = Font(name="Calibri", size=10, bold=True, color="9C5700")

FILL_HDR = PatternFill("solid", fgColor=ACCENT)
FILL_PANEL = PatternFill("solid", fgColor=PANEL)
FILL_INPUT = PatternFill("solid", fgColor="FFF7D6")
FILL_WARN = PatternFill("solid", fgColor="FFEB9C")
THIN = Side(style="thin", color=RULE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

FMT_DATE = "dd mmm yyyy"
FMT_MONTH = "mmm yyyy"
FMT_P = "0.00"
FMT_ML = "#,##0.0"
FMT_GBPM = "£#,##0.0\"m\""
FMT_GBP = "£#,##0"
FMT_PCT = "0.0%"

wb = Workbook()
wb.remove(wb.active)


def sheet(name, tab=None, widths=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    if tab:
        ws.sheet_properties.tabColor = tab
    for col, w in (widths or {}).items():
        ws.column_dimensions[col].width = w
    return ws


def put(ws, ref, value, font=F_BODY, fmt=None, fill=None, align=None, border=False, wrap=False):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if align or wrap:
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
    if border:
        c.border = BOX
    return c


def head(ws, row, col0, labels):
    for i, lab in enumerate(labels):
        c = ws.cell(row, col0 + i, lab)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 42
    return row + 1


def title_block(ws, title, subtitle, note=None):
    put(ws, "B2", title, F_TITLE)
    put(ws, "B3", subtitle, F_SUB)
    if note:
        put(ws, "B4", note, F_NOTE)


def linked_title(sheet_name, cell_ref):
    """Chart title read live off a cell, so it names the current window (same
    pattern as build_dashboard.py)."""
    return Title(tx=ChartText(strRef=StrRef(f"'{sheet_name}'!{cell_ref}")))


# ================================================================ build
def build():
    prices = load_prices()
    hmrc = load_hmrc()
    cpi = load_ons(F_CPI)
    dukes = load_dukes()
    fetchlog = {}
    if os.path.exists(os.path.join(DATA, F_FETCHLOG)):
        fetchlog = json.load(open(os.path.join(DATA, F_FETCHLOG)))

    latest_price = prices["Date"].max()
    weeks = []
    d = START
    while d <= latest_price:
        weeks.append(d)
        d += dt.timedelta(days=7)
    end_default = min(DEFAULT_END, weeks[-1])
    for w in weeks:
        b = w - dt.timedelta(days=BASELINE_OFFSET)
        assert b in set(prices["Date"]), f"no DESNZ price for baseline week {b}"
    last_week_end = weeks[-1] + dt.timedelta(days=6)
    last_month = dt.date(last_week_end.year, last_week_end.month, 1)
    hmrc_last = max(hmrc)
    print(f"  prices to w/c {latest_price}, HMRC volumes to {hmrc_last:%b %Y}, "
          f"CPI to {max(cpi):%b %Y}, DUKES {dukes['year']} road share of white diesel "
          f"{dukes['wd_road'] / dukes['wd_total']:.2%}")

    # ------------------------------------------------------------ Params
    ws = sheet("Params", tab="0000CC", widths={"A": 2, "B": 46, "C": 16, "D": 12, "E": 90})
    title_block(ws, "Parameters", "Blue-on-yellow cells are inputs. Everything else in the workbook "
                "is a live formula off these and the source sheets.")
    P = {}

    def param(row, key, label, value, fmt=None, unit="", source="", is_input=True):
        put(ws, f"B{row}", label, F_BODY)
        c = put(ws, f"C{row}", value, F_INPUT if is_input else F_BODY, fmt=fmt,
                fill=FILL_INPUT if is_input else None, border=True)
        put(ws, f"D{row}", unit, F_NOTE)
        put(ws, f"E{row}", source, F_NOTE)
        P[key] = f"Params!$C${row}"
        return c

    put(ws, "B6", "Window", F_H1)
    param(7, "start", "Crisis window start (week commencing)", START, FMT_DATE,
          source="T&E: 2 Mar 2026, the first Monday after the strikes on Iran. Baseline = same week, 364 days earlier.")
    param(8, "end", "Crisis window end (week commencing, last week included)", end_default, FMT_DATE,
          source="THE single window control (drop-down of available weeks). T&E's EU window (to 6 Sep): "
                 "pick 31 Aug 2026. Fully measured volumes only: pick 22 Jun 2026.")
    param(9, "latest_price", "Per-fill price week (= window end, C8)", f"={P['end']}", FMT_DATE,
          source="The per-fill figures use the last week of the window, so they move with the single window "
                 "control. Latest DESNZ week available: see Prices_Weekly.", is_input=False)
    param(10, "tank", "Tank size for the per-fill figure", 50, "0", "litres", "T&E: 50 L")

    put(ws, "B12", "Average UK diesel van", F_H1)
    param(13, "van_miles_bn", "Van traffic, GB, 2025", 58.8, "0.0", "bn veh-miles",
          "DfT Road traffic estimates in Great Britain 2025 (20 May 2026), traffic by vehicle type.")
    param(14, "van_stock_m", "Licensed LGVs, UK, end 2025", 4.88, "0.00", "million",
          "DfT Vehicle licensing statistics 2025 (29 Apr 2026), VEH1103a. GB traffic / UK stock slightly "
          "understates mileage per van.")
    param(15, "van_km", "Annual distance per van", f"={P['van_miles_bn']}/{P['van_stock_m']}*1000*1.609344",
          "#,##0", "km/yr", "Derived. DfT's last survey (Van Statistics 2019-20) gave 13,200 miles = 21,200 km.",
          is_input=False)
    param(16, "van_co2_km", "Diesel van, average up to 3.5t", 0.25716, "0.00000", "kg CO2e/km",
          "DESNZ GHG conversion factors 2026 (flat file revised 31 Jul 2026): Delivery vehicles > Vans > "
          "Average (up to 3.5 tonnes) > Diesel.")
    param(17, "diesel_co2_l", "Diesel (average biofuel blend)", 2.58354, "0.00000", "kg CO2e/litre",
          "DESNZ GHG conversion factors 2026: Fuels > Liquid fuels > Diesel (average biofuel blend).")
    param(18, "van_l100", "Diesel van fuel use", f"={P['van_co2_km']}/{P['diesel_co2_l']}*100",
          "0.00", "L/100km", "Derived = per-km factor / per-litre factor (about 28.4 UK mpg).", is_input=False)
    param(19, "evan_kwh_km", "Battery-electric van, average up to 3.5t", 0.32519, "0.00000", "kWh/km",
          "DESNZ GHG conversion factors 2026: SECR kWh UK electricity for EVs > Vans > Average (up to 3.5 "
          "tonnes) > BEV. Parameter: real-world figures vary with size and duty cycle.")

    put(ws, "B21", "Electricity for the eVan (home charging)", F_H1)
    put(ws, "B22", "Ofgem price cap, GB average unit rate, Direct Debit, incl. 5% VAT. The workbook strips "
        "the VAT, to match the ex-VAT diesel price a VAT-registered van operator pays. Standing charge left "
        "out (it is paid whether or not a van is charged).", F_NOTE, wrap=True)
    ws.merge_cells("B22:E22")
    ws.row_dimensions[22].height = 28
    r = head(ws, 23, 2, ["Cap period starts", "p/kWh incl. VAT", "", "Source"])
    OFGEM = [(dt.date(2026, 1, 1), 27.69, "ofgem.gov.uk/news/changes-energy-price-cap-between-1-january-and-31-march-2026"),
             (dt.date(2026, 4, 1), 24.67, "ofgem.gov.uk/news/changes-energy-price-cap-between-1-april-and-30-june-2026"),
             (dt.date(2026, 7, 1), 26.11, "ofgem.gov.uk/news/changes-energy-price-cap-between-1-july-and-30-september-2026"),
             (dt.date(2026, 10, 1), None, "Oct-Dec 2026 cap: add when needed")]
    o0 = r
    for start, rate, src in OFGEM:
        put(ws, f"B{r}", start, F_BODY, FMT_DATE, border=True)
        put(ws, f"C{r}", rate, F_INPUT, "0.00", fill=FILL_INPUT, border=True)
        put(ws, f"E{r}", src, F_NOTE)
        r += 1
    P["ofgem_start"] = f"Params!$B${o0}:$B${r - 1}"
    P["ofgem_rate"] = f"Params!$C${o0}:$C${r - 1}"
    r += 1
    param(r, "elec_vat", "VAT on domestic electricity", 0.05, "0%", source="Removed from the cap rate.")
    r += 1
    param(r, "elec_override", "Custom eVan tariff (optional)", None, "0.00", "p/kWh ex-VAT",
          "Leave blank to use the Ofgem cap. Enter a depot/business tariff here to replace it for every week.")
    r += 2

    put(ws, f"B{r}", "Road diesel split by vehicle type", F_H1)
    r += 1
    put(ws, f"B{r}", "DESNZ Energy Consumption in the UK 2025, Table C8 (published 25 Sep 2025), white diesel, "
        "2023 (latest year with a vehicle split; Ricardo/NAEI modelling, biofuels not allocated). Applied "
        "uniformly to the diesel premium, as T&E did with its UNFCCC-based split.", F_NOTE, wrap=True)
    ws.merge_cells(f"B{r}:E{r}")
    ws.row_dimensions[r].height = 28
    r = head(ws, r + 1, 2, ["Vehicle type", "Mt, 2023", "Share", "Note"])
    s0 = r
    for lab, mt, note in [("Cars", 8.455, ""), ("Vans (LGVs)", 5.486, ""),
                          ("HGVs", 3.659 + 1.922, "articulated 3.659 + rigid 1.922"),
                          ("Buses and coaches", 0.697, "")]:
        put(ws, f"B{r}", lab, F_BODY, border=True)
        put(ws, f"C{r}", mt, F_INPUT, "0.000", fill=FILL_INPUT, border=True)
        put(ws, f"D{r}", f"=C{r}/SUM($C${s0}:$C${s0 + 3})", F_BODY, FMT_PCT, border=True)
        put(ws, f"E{r}", note, F_NOTE)
        r += 1
    P["split_label"] = f"Params!$B${s0}:$B${s0 + 3}"
    P["split_share"] = f"Params!$D${s0}:$D${s0 + 3}"
    SPLIT_ROWS = list(range(s0, s0 + 4))
    r += 1

    put(ws, f"B{r}", "Share of HMRC volumes that is road fuel", F_H1)
    r += 1
    put(ws, f"B{r}", f"DESNZ DUKES 2026 Table 3.2, {dukes['year']}, thousand tonnes. HMRC's 'Diesel' is all "
        "full-duty (white) diesel, and since April 2022 construction and other sectors that lost red diesel "
        "burn it off-road too. T&E made the same step for the EU (road = 77% of diesel and gas oil).",
        F_NOTE, wrap=True)
    ws.merge_cells(f"B{r}:E{r}")
    ws.row_dimensions[r].height = 28
    r += 1
    param(r, "wd_road", "White diesel, road transport", dukes["wd_road"], "#,##0.0", "kt",
          "DUKES 3.2, Final consumption > Transport > Road")
    param(r + 1, "wd_total", "White diesel, total demand", dukes["wd_total"], "#,##0.0", "kt",
          f"DUKES 3.2, Total demand. Sensitivity: against final consumption ({dukes['wd_final']:,.1f} kt, "
          "which leaves out offshore oil and gas use) the share is "
          f"{dukes['wd_road'] / dukes['wd_final']:.1%}.")
    param(r + 2, "share_diesel", "Road share of diesel", f"={P['wd_road']}/{P['wd_total']}", FMT_PCT,
          source="Applied to 2026 and 2025 diesel volumes alike.", is_input=False)
    param(r + 3, "p_road", "Petrol, road transport", dukes["p_road"], "#,##0.0", "kt", "DUKES 3.2")
    param(r + 4, "p_total", "Petrol, total demand", dukes["p_total"], "#,##0.0", "kt", "DUKES 3.2")
    param(r + 5, "share_petrol", "Road share of petrol", f"={P['p_road']}/{P['p_total']}", FMT_PCT,
          is_input=False)
    r += 6

    dv = DataValidation(type="list", formula1=f"=Calc_Economy!$B$30:$B${29 + len(weeks)}", allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("C8")

    # ------------------------------------------------------------ Prices_Weekly
    wp = sheet("Prices_Weekly", tab=VIOLET, widths={c: 13 for c in "ABCDEFGHIJK"})
    put(wp, "A1", "DESNZ weekly road fuel prices, UK (pence/litre). Date = the Monday the prices were "
        "collected, applied to the week starting that Monday. Columns H-K are formulas.", F_NOTE)
    head(wp, 2, 1, ["Week commencing", "ULSP pump", "ULSD pump", "ULSP duty", "ULSD duty", "ULSP VAT %",
                    "ULSD VAT %", "ULSP ex-tax", "ULSD ex-tax", "ULSP ex-VAT", "ULSD ex-VAT"])
    for i, row in prices.iterrows():
        rr = 3 + i
        wp.cell(rr, 1, row["Date"]).number_format = FMT_DATE
        for j, k in enumerate(["ULSP_pump", "ULSD_pump", "ULSP_duty", "ULSD_duty", "ULSP_vat", "ULSD_vat"]):
            wp.cell(rr, 2 + j, float(row[k]))
        wp.cell(rr, 8, f"=B{rr}/(1+F{rr}/100)-D{rr}").number_format = FMT_P
        wp.cell(rr, 9, f"=C{rr}/(1+G{rr}/100)-E{rr}").number_format = FMT_P
        wp.cell(rr, 10, f"=B{rr}/(1+F{rr}/100)").number_format = FMT_P
        wp.cell(rr, 11, f"=C{rr}/(1+G{rr}/100)").number_format = FMT_P
    wp.freeze_panes = "B3"
    pl = 2 + len(prices)
    PR = {k: f"Prices_Weekly!${c}$3:${c}${pl}" for k, c in
          [("date", "A"), ("ulsp_pump", "B"), ("ulsd_pump", "C"), ("ulsp_ex", "H"), ("ulsd_ex", "I"),
           ("ulsp_exvat", "J"), ("ulsd_exvat", "K")]}

    def price_at(col, date_expr):
        return f"INDEX({PR[col]},MATCH({date_expr},{PR['date']},0))"

    # ------------------------------------------------------------ CPI
    wc = sheet("CPI", tab="8A8983", widths={"A": 13, "B": 12, "C": 4, "D": 40, "E": 12})
    put(wc, "A1", f"ONS CPI index D7BT (all items, 2015=100), MM23. Release {ons_release(F_CPI)}.", F_NOTE)
    head(wc, 2, 1, ["Month", "CPI index"])
    cm = sorted(m for m in cpi if m >= dt.date(2024, 1, 1))
    for i, m in enumerate(cm):
        wc.cell(3 + i, 1, m).number_format = FMT_MONTH
        wc.cell(3 + i, 2, cpi[m])
    cl = 2 + len(cm)
    CPI_M, CPI_V = f"CPI!$A$3:$A${cl}", f"CPI!$B$3:$B${cl}"
    put(wc, "D3", "Latest month", F_BOLD)
    put(wc, "E3", f"=MAX(A3:A{cl})", F_BODY, FMT_MONTH)
    put(wc, "D4", "Latest 12-month ratio (used where 2026 CPI is not out yet)", F_BOLD, wrap=True)
    put(wc, "E4", f"=INDEX({CPI_V},MATCH(E3,{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(E3,-12),{CPI_M},0))",
        F_BODY, "0.0000")
    wc.row_dimensions[4].height = 28

    def cpi_ratio(date_expr):
        m = f"DATE(YEAR({date_expr}),MONTH({date_expr}),1)"
        return (f"IFERROR(INDEX({CPI_V},MATCH({m},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE({m},-12),{CPI_M},0)),"
                f"CPI!$E$4)")

    # ------------------------------------------------------------ Volumes
    wv = sheet("Volumes", tab="1BAF7A", widths={"A": 13, "B": 13, "C": 13, "D": 11, "E": 14, "F": 14,
                                              "G": 14, "H": 14, "I": 3, "J": 70, "K": 12})
    put(wv, "A1", f"HMRC Hydrocarbon Oils Bulletin ({hmrc_file()}), Table 2c: duty-paid clearances by "
        "calendar month, million litres, UK. Fossil 'Diesel' and 'Unleaded petrol' columns only.", F_NOTE)
    head(wv, 2, 1, ["Month", "HMRC diesel (ML)", "HMRC petrol (ML)", "Status", "Diesel, all uses (ML)",
                    "Petrol, all uses (ML)", "Diesel, road (ML)", "Petrol, road (ML)"])
    vm = []
    m = dt.date(2024, 1, 1)
    while m <= last_month:
        vm.append(m)
        m = month_add(m, 1)
    row_of = {m: 3 + i for i, m in enumerate(vm)}
    # Gap-fill ratio: average YoY change over the war months HMRC has published
    # (Mar 2026 to the latest month), applied to each missing month's 2025 volume.
    ra, rb = row_of[dt.date(START.year, START.month, 1)], row_of[hmrc_last]
    put(wv, "J10", f"Gap-fill ratio, diesel: {vm[ra - 3]:%b}-{hmrc_last:%b %Y} vs same months of 2025",
        F_BOLD)
    put(wv, "K10", f"=SUM(B{ra}:B{rb})/SUM(B{ra - 12}:B{rb - 12})", F_BOLD, "0.0000", fill=FILL_WARN, border=True)
    put(wv, "J11", f"Gap-fill ratio, petrol: {vm[ra - 3]:%b}-{hmrc_last:%b %Y} vs same months of 2025",
        F_BOLD)
    put(wv, "K11", f"=SUM(C{ra}:C{rb})/SUM(C{ra - 12}:C{rb - 12})", F_BOLD, "0.0000", fill=FILL_WARN, border=True)
    for i, m in enumerate(vm):
        rr = 3 + i
        wv.cell(rr, 1, m).number_format = FMT_MONTH
        if m in hmrc:
            wv.cell(rr, 2, hmrc[m][0]).number_format = FMT_ML
            wv.cell(rr, 3, hmrc[m][1]).number_format = FMT_ML
        wv.cell(rr, 4, f'=IF(B{rr}<>"","Measured","Estimated")')
        if m in hmrc:
            wv.cell(rr, 5, f"=B{rr}").number_format = FMT_ML
            wv.cell(rr, 6, f"=C{rr}").number_format = FMT_ML
        else:
            wv.cell(rr, 5, f"=E{rr - 12}*$K$10").number_format = FMT_ML
            wv.cell(rr, 6, f"=F{rr - 12}*$K$11").number_format = FMT_ML
            for c in range(1, 9):
                wv.cell(rr, c).fill = FILL_WARN
        wv.cell(rr, 7, f"=E{rr}*{P['share_diesel']}").number_format = FMT_ML
        wv.cell(rr, 8, f"=F{rr}*{P['share_petrol']}").number_format = FMT_ML
    vl = 2 + len(vm)
    V = {k: f"Volumes!${c}$3:${c}${vl}" for k, c in [("month", "A"), ("status", "D"), ("diesel", "G"),
                                                        ("petrol", "H")]}
    put(wv, "J3", "Estimated months (shaded) are T&E ESTIMATES, not data: the month's 2025 volume x the "
        "average year-on-year change over the war months HMRC has published (K10, K11). This is T&E's "
        "method: it applied the Eurostat volume decline to each missing month's 2025 figure.",
        F_WARN, wrap=True)
    wv.row_dimensions[3].height = 48
    put(wv, "J5", "HMRC clearances record when duty is paid, not when fuel is burned, so single months "
        "are lumpy (e.g. May 2026 diesel -15% YoY, April +7%). Over the whole window this nets out; "
        "don't quote a single week.", F_NOTE, wrap=True)
    wv.row_dimensions[5].height = 40
    put(wv, "J7", "Road columns = all-use volumes x the DUKES road share (Params). Only the road columns "
        "feed the premium.", F_NOTE, wrap=True)
    wv.freeze_panes = "B3"

    def month_idx(date_expr):
        return f"MATCH(DATE(YEAR({date_expr}),MONTH({date_expr}),1),{V['month']},0)"

    def week_volume(key, d):
        """Monthly litres spread evenly over the month's days, summed over the 7 days
        of the week starting d (which can straddle two months)."""
        n1 = f"MIN(7,EOMONTH({d},0)-{d}+1)"
        return (f"({n1}*INDEX({V[key]},{month_idx(d)})/DAY(EOMONTH({d},0))"
                f"+(7-{n1})*INDEX({V[key]},{month_idx(d + '+6')})/DAY(EOMONTH({d}+6,0)))")

    # ------------------------------------------------------------ Calc_Economy
    we = sheet("Calc_Economy", tab=ACCENT)
    widths = [3, 13, 13, 8, 13, 11, 9, 11, 11, 10, 10, 11, 11, 11, 11, 11, 10, 10, 11, 11, 11, 11, 11, 11]
    for i, w in enumerate(widths):
        we.column_dimensions[get_column_letter(i + 1)].width = w
    title_block(we, "UK road-fuel premium since the strikes on Iran",
                "Fuel spending in the crisis window minus spending in the same weeks of 2025, prices "
                "excluding duty and VAT, 2025 inflated to 2026 prices with CPI. T&E method, UK sources.",
                "Diesel is the headline; petrol alongside. Economy-wide cost: taxes treated as neutral, as T&E did.")

    first, last = 30, 29 + len(weeks)
    rng = lambda c: f"${c}${first}:${c}${last}"
    IN, EST, DPREM, PPREM = rng("D"), rng("F"), rng("N"), rng("U")

    put(we, "B6", "Window", F_KPILB)
    put(we, "B7", f'=TEXT({P["start"]},"d mmm")&" - "&TEXT({P["end"]}+6,"d mmm yyyy")&" ("&SUM({IN})&" weeks) vs same weeks of 2025"',
        F_BOLD)
    put(we, "N6", f'="Weekly road-diesel premium, £m (2026 prices), "&TEXT({P["start"]},"d mmm")&" - "&TEXT({P["end"]}+6,"d mmm yyyy")',
        F_NOTE)

    # KPI tiles: label row 9, value row 10, each merged over three columns.
    # Diesel total B10, diesel per day E10, petrol total H10, all road fuel K10.
    kpis = [("B", "Road diesel premium, total", f"=SUM({DPREM})", FMT_GBPM),
            ("E", "Road diesel premium, per day", f"=B10/(SUM({IN})*7)", "£#,##0.0\"m/day\""),
            ("H", "Petrol premium, total", f"=SUM({PPREM})", FMT_GBPM),
            ("K", "All road fuel, total", "=B10+H10", FMT_GBPM)]
    for col, lab, f, fmt in kpis:
        c2 = get_column_letter(ord(col) - 64 + 2)
        put(we, f"{col}9", lab, F_KPILB)
        we.merge_cells(f"{col}9:{c2}9")
        put(we, f"{col}10", f, F_KPI, fmt, align="left")
        we.merge_cells(f"{col}10:{c2}10")
    we.row_dimensions[10].height = 32
    put(we, "H11", f'="£"&TEXT(H10/(SUM({IN})*7),"0.0")&"m/day"', F_NOTE)
    put(we, "K11", f'="£"&TEXT(K10/(SUM({IN})*7),"0.0")&"m/day"', F_NOTE)

    put(we, "B13", "How much of the diesel figure rests on estimated volumes", F_H1)
    put(we, "B14", "Weeks with estimated volumes", F_BODY)
    put(we, "E14", f'=COUNTIFS({IN},1,{EST},"Estimated")', F_BOLD, "0")
    put(we, "B15", "Diesel premium in those weeks", F_BODY)
    put(we, "E15", f'=SUMIFS({DPREM},{IN},1,{EST},"Estimated")', F_BOLD, FMT_GBPM)
    put(we, "F15", "=IF(B10=0,0,E15/B10)", F_BOLD, FMT_PCT)
    put(we, "G15", "of the total", F_NOTE)
    put(we, "B16", "Diesel premium on measured volumes only", F_BODY)
    put(we, "E16", "=B10-E15", F_BOLD, FMT_GBPM)
    for c in "BCDEFGHIJK":
        for rr in (14, 15, 16):
            we[f"{c}{rr}"].fill = FILL_WARN
    put(we, "B17", "Estimated weeks use HMRC volumes that don't exist yet (latest month in the file: "
        f"{hmrc_last:%B %Y}). They are T&E estimates, not data; don't quote the total as fully measured.",
        F_WARN)

    put(we, "B19", "Diesel premium by vehicle type (ECUK 2023 fuel shares, applied uniformly)", F_H1)
    rr = head(we, 20, 2, ["Vehicle type", "", "Share", "£m", "£m/day"])
    we.merge_cells("B20:C20")
    for i, sr in enumerate(SPLIT_ROWS):
        put(we, f"B{rr}", f"=Params!B{sr}", F_BODY, border=True)
        we.merge_cells(f"B{rr}:C{rr}")
        put(we, f"D{rr}", f"=Params!D{sr}", F_BODY, FMT_PCT, border=True)
        put(we, f"E{rr}", f"=$B$10*D{rr}", F_BODY, FMT_GBPM, border=True)
        put(we, f"F{rr}", f"=$E$10*D{rr}", F_BODY, "£#,##0.00\"m\"", border=True)
        rr += 1

    hdr = ["Week commencing", "Week ends", "In window", "Baseline week", "Volumes", "CPI ratio 26/25",
           "Diesel ML 2026", "Diesel ML 2025", "Diesel ex-tax p/L 2026", "Diesel ex-tax p/L 2025",
           "Diesel spend £m 2026", "Diesel spend £m 2025 (2026 prices)", "Diesel premium £m",
           "Petrol ML 2026", "Petrol ML 2025", "Petrol ex-tax p/L 2026", "Petrol ex-tax p/L 2025",
           "Petrol spend £m 2026", "Petrol spend £m 2025 (2026 prices)", "Petrol premium £m",
           "Measured volumes", "Estimated volumes (T&E estimate)", "Chart label"]
    head(we, 29, 2, hdr)
    for i, w in enumerate(weeks):
        r_ = first + i
        A = f"$B{r_}"
        base = f"$E{r_}"
        we.cell(r_, 2, w).number_format = FMT_DATE
        we.cell(r_, 3, f"={A}+6").number_format = FMT_DATE
        we.cell(r_, 4, f"=IF(AND({A}>={P['start']},{A}<={P['end']}),1,0)")
        we.cell(r_, 5, f"={A}-{BASELINE_OFFSET}").number_format = FMT_DATE
        we.cell(r_, 6, f'=IF(OR(INDEX({V["status"]},{month_idx(A)})="Estimated",'
                       f'INDEX({V["status"]},{month_idx(A + "+6")})="Estimated"),"Estimated","Measured")')
        we.cell(r_, 7, f"={cpi_ratio(A)}").number_format = "0.0000"
        # diesel H-N, petrol O-U
        for c0, vk, pk in [(8, "diesel", "ulsd_ex"), (15, "petrol", "ulsp_ex")]:
            L = [get_column_letter(c0 + k) for k in range(7)]
            we.cell(r_, c0, "=" + week_volume(vk, A)).number_format = FMT_ML
            we.cell(r_, c0 + 1, "=" + week_volume(vk, base)).number_format = FMT_ML
            we.cell(r_, c0 + 2, "=" + price_at(pk, A)).number_format = FMT_P
            we.cell(r_, c0 + 3, "=" + price_at(pk, base)).number_format = FMT_P
            we.cell(r_, c0 + 4, f"={L[0]}{r_}*{L[2]}{r_}/100").number_format = FMT_ML
            we.cell(r_, c0 + 5, f"={L[1]}{r_}*{L[3]}{r_}*$G{r_}/100").number_format = FMT_ML
            we.cell(r_, c0 + 6, f"=IF($D{r_}=1,{L[4]}{r_}-{L[5]}{r_},0)").number_format = FMT_ML
        we.cell(r_, 22, f'=IF(AND($D{r_}=1,$F{r_}="Measured"),$N{r_},0)').number_format = FMT_ML
        we.cell(r_, 23, f'=IF(AND($D{r_}=1,$F{r_}="Estimated"),$N{r_},0)').number_format = FMT_ML
        we.cell(r_, 24, f'=TEXT({A},"d mmm")')
        if (w + dt.timedelta(days=6)) >= month_add(hmrc_last, 1):
            for c in (6, 8, 15):
                we.cell(r_, c).fill = FILL_WARN
    we.freeze_panes = "C30"

    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = linked_title("Calc_Economy", "$N$6")
    data = Reference(we, min_col=22, max_col=23, min_row=29, max_row=last)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(Reference(we, min_col=24, min_row=first, max_row=last))
    ch.series[0].graphicalProperties.solidFill = VIOLET
    ch.series[1].graphicalProperties.solidFill = VIOLET_LIGHT
    for sr in ch.series:
        sr.invertIfNegative = False
    ch.y_axis.title = "£m per week"
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.legend.position = "b"
    # openpyxl stamps overlay=1 on titles and legend, drawing them over the plot
    ch.legend.overlay = False
    ch.title.overlay = False
    ch.y_axis.title.overlay = False
    ch.x_axis.tickLblSkip = 4
    ch.x_axis.tickLblPos = "low"
    ch.x_axis.tickMarkSkip = 1
    ch.height, ch.width = 9, 22
    we.add_chart(ch, "N8")

    # ------------------------------------------------------------ Calc_PerVehicle
    wq = sheet("Calc_PerVehicle", tab=YELLOW)
    for i, w in enumerate([3, 42, 2, 16, 16, 12, 12, 12, 12, 12, 12, 12, 12, 12]):
        wq.column_dimensions[get_column_letter(i + 1)].width = w
    title_block(wq, "What the premium means per fill, per car and per van",
                "Driver's-eye figures use the price actually paid: per fill includes duty and VAT; the van "
                "excludes VAT (reclaimed by VAT-registered operators) but includes duty.",
                "Same window as Calc_Economy (Params C8). 2025 prices inflated to 2026 with CPI.")

    put(wq, "B6", "Filling a 50-litre diesel tank", F_H1)
    lp = P["latest_price"]
    rows = [("Price week (window end)", f"={lp}", FMT_DATE),
            ("ULSD pump price, that week (p/L)", "=" + price_at("ulsd_pump", lp), FMT_P),
            ("Same week of 2025", f"={lp}-{BASELINE_OFFSET}", FMT_DATE),
            ("ULSD pump price then (p/L)", "=" + price_at("ulsd_pump", f"({lp}-{BASELINE_OFFSET})"), FMT_P),
            ("CPI ratio 26/25", f"={cpi_ratio(lp)}", "0.0000"),
            ("2025 price in 2026 prices (p/L)", "=D10*D11", FMT_P),
            ("Extra cost of a full tank", f"={P['tank']}*(D8-D12)/100", "£#,##0.00")]
    for i, (lab, f, fmt) in enumerate(rows):
        put(wq, f"B{7 + i}", lab, F_BOLD if i == 6 else F_BODY)
        put(wq, f"D{7 + i}", f, F_KPI if i == 6 else F_BODY, fmt)
    wq.row_dimensions[13].height = 30

    put(wq, "B16", "Average UK diesel van over the window", F_H1)
    first_q, last_q = 40, 39 + len(weeks)
    rq = lambda c: f"${c}${first_q}:${c}${last_q}"
    vrows = [("Distance in the window (km)", f"=SUMPRODUCT({rq('C')})*{P['van_km']}*7/365", "#,##0"),
             ("Extra diesel cost vs same weeks of 2025", f"=SUM({rq('H')})", "£#,##0"),
             ("  per week", f"=D18/SUM({rq('C')})", "£#,##0"),
             ("Diesel van fuel cost, crisis window", f"=SUM({rq('I')})", "£#,##0"),
             ("Electric van charging cost, same window", f"=SUM({rq('J')})", "£#,##0"),
             ("Saving from running an electric van instead", "=D20-D21", "£#,##0")]
    for i, (lab, f, fmt) in enumerate(vrows):
        put(wq, f"B{17 + i}", lab, F_BOLD if i in (1, 5) else F_BODY)
        put(wq, f"D{17 + i}", f, F_KPI if i in (1, 5) else F_BODY, fmt)
        if i in (1, 5):
            wq.row_dimensions[17 + i].height = 30
    put(wq, "B24", "Van parameters (Params): "
        "annual km from DfT traffic / licensed stock; L/100km and kWh/km from the DESNZ 2026 GHG "
        "conversion factors (average van up to 3.5t). eVan charged at home at the Ofgem cap rate "
        "(ex-VAT) unless a custom tariff is set; no public charging, no standing charge.", F_NOTE, wrap=True)
    wq.merge_cells("B24:K24")
    wq.row_dimensions[24].height = 40

    # average diesel car: T&E's EU assumptions next to UK ones, pump prices incl. tax
    put(wq, "B26", "Average UK diesel car over the window", F_H1)
    head(wq, 27, 4, ["T&E assumptions", "UK assumptions"])
    car_rows = [("Annual distance (km)", 10000, "=Crosscheck_Parc!$C$18", "#,##0"),
                ("Fuel use (L/100km)", 6.91, "=Crosscheck_Parc!$S$60", "0.00"),
                ("Litres per week", "=D28*7/365*D29/100", "=E28*7/365*E29/100", "0.0"),
                ("Extra cost vs same weeks of 2025 (incl. duty and VAT)",
                 f"=D30*SUMPRODUCT({rq('C')},{rq('M')})/100", f"=E30*SUMPRODUCT({rq('C')},{rq('M')})/100",
                 "£#,##0"),
                ("  per week", f"=D31/SUM({rq('C')})", f"=E31/SUM({rq('C')})", "£#,##0.00")]
    for i, (lab, a, b, fmt) in enumerate(car_rows):
        r_ = 28 + i
        put(wq, f"B{r_}", lab, F_BOLD if i == 3 else F_BODY)
        for col, v in (("D", a), ("E", b)):
            is_in = not str(v).startswith("=")
            put(wq, f"{col}{r_}", v, F_KPI if i == 3 else (F_INPUT if is_in else F_BODY), fmt,
                fill=FILL_INPUT if is_in else None)
    wq.row_dimensions[31].height = 30
    put(wq, "B33", "T&E: 6.91 L/100km and 10,000 km a year (EU average; 'A continent squeezed', methodology). UK: "
        "8,000 miles a year for diesel cars (DfT NTS0901a 2025, England, self-reported) and the parc "
        "cross-check's average real-world fuel use (VEH9901 CO2 bands + DESNZ uplift). Pump prices incl. "
        "duty and VAT, as T&E. Quote the T&E column next to T&E's EU EUR142; the UK column rests on more "
        "assumptions.", F_NOTE, wrap=True)
    wq.merge_cells("B33:K33")
    wq.row_dimensions[33].height = 40

    head(wq, 39, 2, ["Week commencing", "In window", "CPI ratio", "ULSD ex-VAT p/L 2026",
                     "ULSD ex-VAT p/L 2025", "Electricity p/kWh ex-VAT", "Extra diesel cost £",
                     "Diesel cost 2026 £", "eVan cost 2026 £", "ULSD pump p/L 2026",
                     "ULSD pump p/L 2025", "Extra p/L incl. tax (2026 prices)"])
    km_wk = f"{P['van_km']}*7/365"
    for i, w in enumerate(weeks):
        r_ = first_q + i
        A = f"$B{r_}"
        wq.cell(r_, 2, f"=Calc_Economy!B{first + i}").number_format = FMT_DATE
        wq.cell(r_, 3, f"=Calc_Economy!D{first + i}")
        wq.cell(r_, 4, f"=Calc_Economy!G{first + i}").number_format = "0.0000"
        wq.cell(r_, 5, "=" + price_at("ulsd_exvat", A)).number_format = FMT_P
        wq.cell(r_, 6, "=" + price_at("ulsd_exvat", f"({A}-{BASELINE_OFFSET})")).number_format = FMT_P
        wq.cell(r_, 7, f'=IF(ISNUMBER({P["elec_override"]}),{P["elec_override"]},'
                       f'INDEX({P["ofgem_rate"]},MATCH({A},{P["ofgem_start"]},1))/(1+{P["elec_vat"]}))'
                ).number_format = FMT_P
        l_km = f"{P['van_l100']}/100"
        wq.cell(r_, 8, f"=$C{r_}*{km_wk}*{l_km}*(E{r_}-F{r_}*D{r_})/100").number_format = "#,##0.00"
        wq.cell(r_, 9, f"=$C{r_}*{km_wk}*{l_km}*E{r_}/100").number_format = "#,##0.00"
        wq.cell(r_, 10, f"=$C{r_}*{km_wk}*{P['evan_kwh_km']}*G{r_}/100").number_format = "#,##0.00"
        wq.cell(r_, 11, "=" + price_at("ulsd_pump", A)).number_format = FMT_P
        wq.cell(r_, 12, "=" + price_at("ulsd_pump", f"({A}-{BASELINE_OFFSET})")).number_format = FMT_P
        wq.cell(r_, 13, f"=K{r_}-L{r_}*D{r_}").number_format = FMT_P

    # ------------------------------------------------------------ Crosscheck_Parc
    # Bottom-up: licensed diesel cars and vans x mileage x real-world fuel use,
    # compared with the HMRC top-down volumes. A cross-check, not the headline.
    parc, parc_meta = load_parc()
    wx = sheet("Crosscheck_Parc", tab="E87BA4")
    for i, w in enumerate([3, 34, 12, 12, 12, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 11, 12, 11, 11, 11]):
        wx.column_dimensions[get_column_letter(i + 1)].width = w
    title_block(wx, "Cross-check: diesel use built up from the vehicle parc",
                f"DfT VEH9901, licensed road-using diesel cars and vans, {parc_meta['coverage']} "
                f"({parc_meta['updated']}). Vehicles x annual mileage x real-world fuel use, against the HMRC route.",
                "A CROSS-CHECK resting on mileage and real-world-uplift assumptions. The headline stays on HMRC "
                "volumes, which are measured litres. HGVs and buses are not in VEH9901.")
    wx["B4"].font = F_WARN

    BANDS = [("B: 1 to 50", 25), ("C: 51 to 75", 63), ("D: 76 to 90", 83), ("E: 91 to 100", 95.5),
             ("F: 101 to 110", 105.5), ("G: 111 to 130", 120.5), ("H: 131 to 150", 140.5),
             ("I: 151 to 170", 160.5), ("J: 171 to 190", 180.5), ("K: 191 to 225", 208),
             ("L: 226 to 255", 240.5), ("M: 256+", 280)]
    NB = len(BANDS)
    bc = [get_column_letter(3 + i) for i in range(NB)]           # C..N band counts
    cX, cTot, cAvg, cUp, cL, cML = (get_column_letter(3 + NB + k) for k in range(6))  # O..T
    YEARS = list(range(2002, 2027))
    UPLIFT = {2007: .1565, 2008: .1830, 2009: .2095, 2010: .2360, 2011: .2625, 2012: .2763, 2013: .2900,
              2014: .3333, 2015: .4150, 2016: .3800, 2017: .3150, 2018: .3150, 2019: .3150, 2020: .2225,
              2021: .2248, 2022: .2275, 2023: .2295, 2024: .2299, 2025: .2301}

    # assumptions (rows 17-27), bands (29-31), car table (34-60), van table (63-89)
    put(wx, "B16", "Assumptions", F_H1)
    X = {}

    def xparam(row, key, label, value, fmt, unit, source, is_input=True):
        put(wx, f"B{row}", label, F_BODY)
        put(wx, f"C{row}", value, F_INPUT if is_input else F_BODY, fmt=fmt,
            fill=FILL_INPUT if is_input else None, border=True)
        put(wx, f"D{row}", unit, F_NOTE)
        put(wx, f"E{row}", source, F_NOTE)
        X[key] = f"$C${row}"

    xparam(17, "car_mi", "Diesel car mileage", 8000, "#,##0", "miles/yr",
           "DfT NTS0901a, 2025, diesel cars (England, respondent-estimated; 2024: 8,300). One average for all ages.")
    xparam(18, "car_km", "  in km", "=C17*1.609344", "#,##0", "km/yr", "", is_input=False)
    xparam(19, "van_bnmi", "Van traffic, GB, 2025", f"={P['van_miles_bn']}", "0.0", "bn veh-miles",
           "DfT Road traffic estimates 2025 (same input as Params).", is_input=False)
    xparam(20, "van_dsl", "Diesel share of LGV vehicle-km, 2025", 0.9364, "0.0%", "",
           "DfT TAG data book v2.03 (May 2026), Table A1.3.9 (modelled).")
    xparam(21, "van_n", "Diesel vans in VEH9901", None, "#,##0", "vans",
           "Sum of the van table below (excludes vehicles DfT can't allocate to a local authority).",
           is_input=False)
    xparam(22, "van_km", "Distance per diesel van", "=C19*1E9*C20/C21*1.609344", "#,##0", "km/yr",
           "Derived. DfT Van Statistics 2019-20 (VAN0111) gave 13,243 miles = 21,300 km for all vans.",
           is_input=False)
    xparam(23, "gpl", "CO2 per litre of diesel", 2628.2, "#,##0.0", "g/L",
           "DESNZ GHG conversion factors 2026, diesel (100% mineral), 2.6282 kg CO2/L. l/100km = g/km / (g/L / 100).")
    xparam(24, "van_up", "Real-world uplift, vans", 0.15, "0.0%", "",
           "DESNZ 2026 GHG methodology: flat 15% for vans (no time series).")
    xparam(25, "car_up_old", "Real-world uplift, cars before 2007", 0.15, "0.0%", "",
           "DESNZ 2026 GHG methodology: flat 15% used before its 2007 series starts.")
    put(wx, "B26", "Missing CO2 bands", F_BODY)
    put(wx, "E26", "Cars: each registration year's banded average. Vans registered before 2012 (DfT: van CO2 "
        "only robust from 2012; most have no band): the 2012 van average.", F_NOTE)
    put(wx, "B27", "Keepership, age", F_BODY)
    put(wx, "E27", "One mileage per vehicle type for all ages and keepers. Older vehicles drive less and company "
        "cars more, so this is a simple average, like T&E's single 10,000 km.", F_NOTE)

    put(wx, "B29", "CO2 band midpoints (g/km)", F_H1)
    for i, (lab, mid) in enumerate(BANDS):
        put(wx, f"{bc[i]}30", lab, F_HDR, fill=FILL_HDR, align="center", wrap=True, border=True)
        put(wx, f"{bc[i]}31", mid, F_INPUT, "0.0", fill=FILL_INPUT, border=True, align="center")
    wx.row_dimensions[30].height = 30
    put(wx, "B31", "Midpoint of each VED band (post-2017 bands)", F_NOTE)
    put(wx, "O31", "Band M (256+) has no top: 280 assumed.", F_NOTE)
    MIDS = f"$C$31:${bc[-1]}$31"

    def parc_table(top, body, label, up_rule):
        put(wx, f"B{top - 1}", label, F_H1)
        head(wx, top, 2, ["Year first registered"] + [b for b, _ in BANDS] +
             ["No band [x]", "Total", "Avg CO2 g/km (banded)", "Real-world uplift", "Real-world L/100km",
              "Litres/yr (ML)"])
        s = parc[parc.BodyType == body].pivot_table(index="YearFirstReg", columns="CO2_Band",
                                                    values="Number", aggfunc="sum").fillna(0)
        rows = {}
        for j, y in enumerate(YEARS):
            r_ = top + 1 + j
            rows[y] = r_
            put(wx, f"B{r_}", f"{y} or earlier" if y == 2002 else y, F_BODY, border=True)
            for i, (lab, _) in enumerate(BANDS):
                v = float(s.loc[y, lab]) if (y in s.index and lab in s.columns) else 0
                put(wx, f"{bc[i]}{r_}", v, F_BODY, "#,##0", border=True)
            put(wx, f"{cX}{r_}", float(s.loc[y, "[x]"]) if y in s.index and "[x]" in s.columns else 0,
                F_BODY, "#,##0", border=True)
            put(wx, f"{cTot}{r_}", f"=SUM(C{r_}:{cX}{r_})", F_BOLD, "#,##0", border=True)
            put(wx, f"{cAvg}{r_}", f"=SUMPRODUCT(C{r_}:{bc[-1]}{r_},{MIDS})/SUM(C{r_}:{bc[-1]}{r_})",
                F_BODY, "0.0", border=True)
            up = up_rule(y, r_)
            put(wx, f"{cUp}{r_}", up, F_INPUT if isinstance(up, float) else F_BODY, "0.0%",
                fill=FILL_INPUT if isinstance(up, float) else None, border=True)
            put(wx, f"{cL}{r_}", f"={cAvg}{r_}/({X['gpl']}/100)*(1+{cUp}{r_})", F_BODY, "0.00", border=True)
        return rows

    def car_up(y, r_):
        if y < 2007:
            return f"={X['car_up_old']}"
        return UPLIFT.get(y, f"={cUp}{r_ - 1}")          # 2026: carry 2025

    car_rows = parc_table(34, "Cars", "Diesel cars", car_up)
    van_rows = parc_table(64, "Light goods vehicles", "Diesel vans (LGVs)", lambda y, r_: f"={X['van_up']}")
    # pre-2012 vans take the 2012 average; litres use each table's own mileage
    for y, r_ in van_rows.items():
        if y < 2012:
            wx[f"{cAvg}{r_}"].value = f"={cAvg}{van_rows[2012]}"
            wx[f"{cAvg}{r_}"].fill = FILL_WARN
    for rows, km in ((car_rows, X["car_km"]), (van_rows, X["van_km"])):
        for r_ in rows.values():
            put(wx, f"{cML}{r_}", f"={cTot}{r_}*{cL}{r_}/100*{km}/1E6", F_BODY, "#,##0.0", border=True)
    put(wx, f"{cL}33", "DESNZ uplift: NEDC-based to 2019, WLTP from 2020 (2026 carries 2025)", F_NOTE)
    ct, vt = car_rows[2026] + 1, van_rows[2026] + 1
    assert ct == 60, "Calc_PerVehicle's car block reads Crosscheck_Parc!S60"
    for tr, rows in ((ct, car_rows), (vt, van_rows)):
        a, b = min(rows.values()), max(rows.values())
        put(wx, f"B{tr}", "Total", F_BOLD, border=True)
        for c in bc + [cX, cTot, cML]:
            put(wx, f"{c}{tr}", f"=SUM({c}{a}:{c}{b})", F_BOLD, "#,##0" if c != cML else "#,##0.0", border=True)
        put(wx, f"{cL}{tr}", f"=SUMPRODUCT({cTot}{a}:{cTot}{b},{cL}{a}:{cL}{b})/{cTot}{tr}", F_BOLD, "0.00",
            border=True)
    wx["C21"].value = f"={cTot}{vt}"

    # results block (rows 6-14)
    put(wx, "B6", "Does the parc agree with HMRC?", F_H1)
    head(wx, 7, 2, ["", "Parc (bottom-up)", "HMRC route", "Parc / HMRC"])
    y25 = [row_of[dt.date(2025, mo, 1)] for mo in (1, 12)]
    hmrc25 = f"SUM(Volumes!$B${y25[0]}:$B${y25[1]})*{P['share_diesel']}"
    sh_car, sh_van = f"Params!$D${SPLIT_ROWS[0]}", f"Params!$D${SPLIT_ROWS[1]}"
    res = [("Diesel cars, litres a year (ML)", f"={cML}{ct}", f"={hmrc25}*{sh_car}"),
           ("Diesel vans, litres a year (ML)", f"={cML}{vt}", f"={hmrc25}*{sh_van}"),
           ("Cars + vans, litres a year (ML)", "=C8+C9", "=D8+D9")]
    for i, (lab, a, b) in enumerate(res):
        r_ = 8 + i
        put(wx, f"B{r_}", lab, F_BOLD if i == 2 else F_BODY, border=True)
        put(wx, f"C{r_}", a, F_BOLD if i == 2 else F_BODY, "#,##0", border=True)
        put(wx, f"D{r_}", b, F_BOLD if i == 2 else F_BODY, "#,##0", border=True)
        put(wx, f"E{r_}", f"=C{r_}/D{r_}", F_BOLD, FMT_PCT, border=True)
    ce = lambda c: f"Calc_Economy!${c}${first}:${c}${last}"
    put(wx, "B12", "Cars + vans diesel premium, window (£m)", F_BOLD, border=True)
    put(wx, "C12", f"=C10/365*7*SUMPRODUCT({ce('D')},{ce('J')}-{ce('K')}*{ce('G')})/100", F_BOLD, FMT_GBPM,
        border=True)
    put(wx, "D12", f"=Calc_Economy!$B$10*({sh_car}+{sh_van})", F_BOLD, FMT_GBPM, border=True)
    put(wx, "E12", "=C12/D12", F_BOLD, FMT_PCT, border=True)
    put(wx, "B13", "HMRC route: 2025 HMRC diesel x DUKES road share x ECUK car/van shares. Premium: the headline x "
        "the same shares. Parc route: the same volume in both years (no 2026 demand fall), so it is a "
        "price-only premium and runs slightly higher for that reason.", F_NOTE, wrap=True)
    wx.merge_cells("B13:T13")
    wx.row_dimensions[13].height = 30

    # ------------------------------------------------------------ Notes
    wn = sheet("Notes", tab="8A8983", widths={"A": 2, "B": 30, "C": 120})
    title_block(wn, "Method and sources", "UK recreation of T&E, 'A continent squeezed' (23 Sep 2026), "
                "methodology pp20-22. Built by scripts/build_diesel_premium.py on "
                f"{dt.date.today():%d %b %Y}.")
    fl = lambda n: f" Fetched {fetchlog[n]['fetched']}." if n in fetchlog else ""
    notes = [
        ("What the premium is", "Spending on road fuel in each crisis week minus spending in the same week of "
         "2025 (364 days earlier), prices excluding duty and VAT, 2025 spend inflated to 2026 prices with CPI. "
         "It is a year-on-year change in spending, not a diesel-versus-petrol gap, and it uses no parc data. "
         "Because it is spending, lower 2026 volumes reduce it."),
        ("Prices", "DESNZ 'Weekly road fuel prices' (UK), pump price, duty and VAT per week. Ex-tax = pump / "
         "(1 + VAT) - duty. Duty was 52.95p/L throughout Mar 2025-Sep 2026 (the 1 Sep 2026 rise was cancelled "
         "on 20 May 2026), so duty changes don't affect the comparison." + fl(F_PRICES)),
        ("Volumes", f"HMRC Hydrocarbon Oils Bulletin ({hmrc_file()}), Table 2c, fossil Diesel and Unleaded "
         "petrol clearances (biofuels excluded, as T&E excluded them). Monthly litres are spread evenly over "
         "each month's days and summed into Monday-start weeks. The bulletin is now six-monthly; the next "
         "release (Jul-Dec 2026) is expected around end of January 2027, not confirmed."),
        ("Gap-fill (ESTIMATE)", "Months HMRC has not published: that month's 2025 volume x the average "
         "year-on-year change over the war months HMRC has published (Mar-Jun 2026: diesel about -2.2%, "
         "petrol about +2.1%). This is T&E's method, which applied its Eurostat volume decline (-3.2%) to "
         "each missing month's 2025 figure. Every week touching such a month is flagged Estimated and the "
         "headline shows the share resting on it."),
        ("Road share", f"DUKES 2026 Table 3.2 ({dukes['year']}): road transport is "
         f"{dukes['wd_road'] / dukes['wd_total']:.1%} of white (full-duty) diesel demand; the rest is "
         "commercial, industry (construction included) and offshore oil and gas. Applied to HMRC diesel "
         "volumes in both years. Petrol is 100% road. T&E's EU equivalent was 77% of diesel and gas oil, "
         "where heating oil and farm diesel sit in the same volume." + fl(F_DUKES)),
        ("Inflation", "ONS CPI D7BT, same-month ratio 2026/2025. Where the 2026 month is not out yet, the latest "
         "12-month ratio is used." + fl(F_CPI)),
        ("Vehicle split", "DESNZ ECUK 2025 Table C8, white diesel by vehicle type, 2023. T&E used UNFCCC-based "
         "estimates. Applied uniformly, which (as T&E notes) probably overstates cars' share, because car "
         "demand responds to price more than freight."),
        ("Window", "Default: w/c 2 Mar - w/c 14 Sep 2026 (the last complete week at build time). One control: "
         "Params C8. T&E's EU window was 2 Mar - 6 Sep 2026 (27 whole weeks; the briefing calls it 28, "
         "counting the price week ending 7 Sep); the same UK window is end = w/c 31 Aug 2026. "
         "For measured volumes only, end = 22 Jun 2026."),
        ("Where this departs from T&E", "(1) DESNZ Monday prices applied to the week they start, where T&E "
         "lagged the Oil Bulletin by a week. (2) HMRC clearances instead of Eurostat Gross Inland "
         "Deliveries: both are lumpy by month. (3) Baseline volumes are HMRC actuals, not T&E's "
         "UNFCCC-based estimate with a seasonal profile. (4) ECUK split, not UNFCCC. (5) Per-van figure "
         "added (T&E did cars and a German truck). (6) No per-car, truck, scrappage, short-term-measures "
         "or 2035 figures: out of scope."),
        ("Per fill", "50 L x (ULSD pump price in the last week of the window (Params C8) - the same week of 2025 in 2026 prices). "
         "Includes duty and VAT: the driver's view, as T&E did."),
        ("Per car", "Average UK diesel car, two columns: T&E's EU assumptions (6.91 L/100km, 10,000 km/yr), "
         "the like-for-like figure next to T&E's EUR142; and UK assumptions (8,000 miles, NTS0901a; fuel use "
         "from the parc cross-check). Pump prices incl. duty and VAT, 2025 in 2026 prices."),
        ("Per van", "Average UK van. Distance from DfT traffic / licensed stock; fuel use derived from the "
         "DESNZ GHG conversion factors. Diesel ex-VAT including duty. The eVan is charged at the Ofgem cap "
         "unit rate ex-VAT (home charging). These are parameters, not measurements."),
        ("Parc cross-check", "Crosscheck_Parc: DfT VEH9901 diesel cars and vans (by CO2 band and year of "
         "first registration) x one average mileage per type (NTS0901a for cars; DfT traffic x TAG diesel "
         "share / diesel vans for vans) x real-world fuel use (band midpoint / 26.282 x DESNZ real-world "
         "uplift). Compared with 2025 HMRC road diesel x ECUK car/van shares. An independent check on "
         "the volumes, resting on assumptions; not the headline."),
        ("Coverage", "Prices UK; HMRC volumes UK; DUKES road share UK; DfT van traffic GB (van stock UK). Small mismatches, flagged."),
        ("Status", "Separate from UK_ZEV_Dashboard.xlsx, which is Dataforce based; not covered by "
         "audit_dashboard.py. Check with scripts/check_diesel_premium.py. Estimated weeks have the same "
         "standing as Annual_Trends section 2: never quote them as measured."),
    ]
    r = 6
    for k, v in notes:
        put(wn, f"B{r}", k, F_BOLD)
        put(wn, f"C{r}", v, F_WARN if "ESTIMATE" in k else F_BODY, wrap=True)
        wn.row_dimensions[r].height = 15 * (1 + len(v) // 115)
        wn[f"B{r}"].alignment = Alignment(vertical="top")
        r += 1

    # sheet order: headline first
    wb.move_sheet("Calc_Economy", offset=-wb.sheetnames.index("Calc_Economy"))
    wb.move_sheet("Calc_PerVehicle", offset=1 - wb.sheetnames.index("Calc_PerVehicle"))
    wb.active = 0
    wb.calculation.fullCalcOnLoad = True

    wb.save(STAGING)
    try:
        os.replace(STAGING, OUT)
    except PermissionError:
        sys.exit(f"{OUT} is open (probably in Excel). Close it and rerun; the build is at {STAGING}.")
    print(f"  wrote {OUT}  ({len(weeks)} weeks, default end w/c {end_default})")


if __name__ == "__main__":
    if "--fetch" in sys.argv:
        fetch()
    build()
