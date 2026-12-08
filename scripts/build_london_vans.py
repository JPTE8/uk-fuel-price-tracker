"""Build London_Van_Fuel_Shocks.xlsx: what London's vans have paid in extra diesel since
the 2026 oil shock began, and how much of that they would have avoided had they been
electric. (A first version also covered 2022; the user narrowed it to 2026 on 2026-10-12.)

Standalone. DESNZ / DfT / ONS based, nothing from the Dataforce dashboard and not the
same method as UK_Diesel_Premium.xlsx (no London fuel sales exist, so volumes come from
DESNZ's local-authority road fuel model instead of HMRC clearances).

    python scripts/build_london_vans.py
    python scripts/check_london_vans.py      # independent re-derivation + Excel recalc

Sources (all in data/london_vans/, URLs on the Sources sheet):
    DESNZ sub-national road transport fuel consumption 2005-2024 (London diesel LGV, ktoe)
    DUKES A.1-A.3 (white diesel calorific values, litres per tonne)
    DfT road traffic, region by vehicle type (London LGV vehicle-miles)
    DfT VEH1103 (UK licensed LGVs by fuel, for the 2024 -> 2026 roll-forward)
    DESNZ weekly road fuel prices; ONS CPI (D7BT)
    DESNZ QEP 3.4.2 non-domestic electricity prices incl. CCL
    DfT Van Survey 2019-20 (VAN0411, London business-kept share of van mileage)
"""
import datetime as dt
import os

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "london_vans")
OUT = os.environ.get("LV_OUT") or os.path.join(ROOT, "fuel_prices/london_vans/London_Van_Fuel_Shocks.xlsx")

F_SUBNAT = "subnational-road-transport-fuel-consumption-tables-2005-2024.xlsx"
F_DUKES = "DUKES_A.1-A.3.xlsx"
F_TRAFFIC = "region_traffic_by_vehicle_type.csv"
F_FLEET = "veh1103.ods"
F_PRICES = "weekly_road_fuel_prices_2018-2026.csv"
F_CPI = "ons_cpi_d7bt.csv"
F_QEP = "table_341.xlsx"
F_VANS = "van-statistics-2019-to-2020.ods"

SOURCES = [
    ("DESNZ, Sub-national road transport fuel consumption statistics 2005-2024 (published 30 Jun 2026)",
     "https://www.gov.uk/government/statistics/uk-road-transport-fuel-consumption-at-regional-and-local-authority-level-2005-to-2024",
     F_SUBNAT),
    ("DESNZ, same release: methodology summary 2005-2024 (6.9% bottom-up excess over DUKES for diesel, "
     "LGV EV share 2.94% of vkm in 2024)",
     "https://assets.publishing.service.gov.uk/media/6a3ba0f5eaee00074150f312/subnational-road-transport-fuel-consumption-2024-methodology-report.pdf",
     "subnational-road-transport-fuel-consumption-2024-methodology-report.pdf"),
    ("DESNZ, DUKES Annex A.1-A.3: calorific values and density of fuels", "https://www.gov.uk/government/statistics/dukes-calorific-values", F_DUKES),
    ("DfT, Road traffic statistics: region traffic by vehicle type", "https://roadtraffic.dft.gov.uk/downloads", F_TRAFFIC),
    ("DfT, VEH1103 licensed vehicles by body type and fuel type (23 Sep 2026)",
     "https://www.gov.uk/government/statistical-data-sets/vehicle-licensing-statistics-data-tables", F_FLEET),
    ("DESNZ, Weekly road fuel prices (CSV 2018 onwards)", "https://www.gov.uk/government/statistics/weekly-road-fuel-prices", F_PRICES),
    ("ONS, CPI index 00: all items 2015=100 (D7BT)", "https://www.ons.gov.uk/economy/inflationandpriceindices/timeseries/d7bt/mm23", F_CPI),
    ("DESNZ, QEP Table 3.4.2: prices of fuels purchased by non-domestic consumers incl. CCL (29 Sep 2026)",
     "https://www.gov.uk/government/statistical-data-sets/gas-and-electricity-prices-in-the-non-domestic-sector", F_QEP),
    ("DfT, Van statistics 2019-20 (Van Survey), VAN0411", "https://www.gov.uk/government/statistics/van-statistics-2019-to-2020", F_VANS),
    ("Zapmap Charging Price Index: 50kW+ PAYG 79p/kWh in Sep 2026, both categories up ~4% on Sep 2025 (page updated 7 Oct 2026)",
     "https://www.zapmap.com/ev-stats/charging-price-index", ""),
    ("DESNZ GHG conversion factors 2026: battery-electric van, average up to 3.5t, 0.32519 kWh/km; diesel van "
     "0.25716 kg CO2e/km over 2.58354 kg/L = 9.95 L/100km (same values as UK_Diesel_Premium.xlsx)",
     "https://www.gov.uk/government/collections/government-conversion-factors-for-company-reporting", ""),
    ("DESNZ, ECUK 2025 Table C8: LGV white diesel 5.486 Mt in 2023 (cross-check only)",
     "https://www.gov.uk/government/statistics/energy-consumption-in-the-uk-2025", ""),
]

YEARS = list(range(2019, 2027))         # Volumes sheet columns
SUBNAT_YEARS = list(range(2019, 2025))  # published sub-national years
BANDS = ["Very Small", "Small", "Small/Medium", "Medium"]
CALC_START = dt.date(2025, 1, 6)
CPI_REF, CPI_RATIO = "Params!$C$36", "Params!$C$37"
BB_ROW0 = 50                            # first Summary building-block row

DEFAULTS = {
    "label": "2026 oil shock (Iran)", "start": dt.date(2026, 3, 2),
    "pre_weeks": 4,
    "toe_gj": 41.868, "dukes_excess": 0.069, "basis": "Gross", "traffic_growth_2026": 0.0,
    "ev_vkm_2024": 0.0294,
    "evan_kwh_km": 0.32519, "evan_uplift": 0.0, "band": "Small", "public_share": 0.0,
    # public rapid charging, ex-VAT (PAYG prices include 20% VAT; businesses reclaim it)
    "pub_rise": round((79 - 79 / 1.04) / 1.2, 2),                            # 2.53, Zapmap
    "pub_level": round(79 / 1.2, 2),                                          # 65.83
    "ghg_l100": 0.25716 / 2.58354 * 100,
    "ecuk_lgv_2023_kt": 5486.0,
}


# ================================================================ load
def load_subnational():
    x = pd.ExcelFile(os.path.join(DATA, F_SUBNAT))
    boroughs, uk, desnz_tot = {}, {}, {}
    for y in SUBNAT_YEARS:
        d = x.parse(str(y), header=3)
        d.columns = [str(c).replace("\n", "").strip() for c in d.columns]
        lon = d[d["Local Authority Code"].astype(str).str.startswith("E09")]
        assert len(lon) == 33, f"{y}: expected 33 London boroughs, got {len(lon)}"
        for _, r in lon.iterrows():
            boroughs.setdefault(r["Local Authority Code"], {"area": r["Region"], "name": r["Local Authority [Note 4]"]})[y] = \
                float(r["Diesel LGV total"])
        u = d[d["Local Authority Code"] == "K02000001"].iloc[0]
        uk[y] = {"dlgv": float(u["Diesel LGV total"]), "bio": float(u["of which: bioenergy [Note 6]"]),
                 "all": float(u["Fuel consumption by all vehicles"])}
        lt = d[d["Local Authority [Note 4]"].astype(str).isin(["Inner London total", "Outer London total"])]
        desnz_tot[y] = float(lt["Diesel LGV total"].sum())
    return boroughs, uk, desnz_tot


def load_dukes():
    x = pd.ExcelFile(os.path.join(DATA, F_DUKES))
    out = {}
    for key, sheet, hdr_row in (("gcv", "A.1", 6), ("ncv", "A.2", 6), ("lpt", "A.3", 4)):
        d = x.parse(sheet, header=None)
        hdr = d.iloc[hdr_row].tolist()
        row = d[d[0].astype(str).str.startswith("White diesel")].iloc[0].tolist()
        out[key] = {int(float(h)): float(v) for h, v in zip(hdr[1:], row[1:])
                    if str(h)[:2] in ("19", "20") and str(v) not in ("[x]", "nan")}
    return out


def load_traffic():
    t = pd.read_csv(os.path.join(DATA, F_TRAFFIC))
    lon = t[t["region_name"] == "London"].set_index("year")
    gb = t.groupby("year")[["LGVs", "all_motor_vehicles"]].sum()
    return {int(y): {"lon_lgv": float(lon.loc[y, "LGVs"]), "gb_lgv": float(gb.loc[y, "LGVs"]),
                     "lon_all": float(lon.loc[y, "all_motor_vehicles"])}
            for y in lon.index if y >= 2015}


def load_fleet():
    d = pd.read_excel(os.path.join(DATA, F_FLEET), engine="odf", sheet_name="VEH1103a_RoadUsing", header=4)
    v = d[(d["Geography"] == "United Kingdom") & (d["Body Type"] == "Light goods vehicles")].copy()
    v["year"] = v["Date"].astype(str).str[:4].astype(int)
    v["q"] = v["Date"].astype(str).str[6].astype(int)
    v = v[v["year"] >= 2019]
    return [(r["Date"], r["year"], r["q"], float(r["Petrol"]), float(r["Diesel"]),
             float(r["Battery electric"]), float(r["Total"])) for _, r in v.iterrows()]


def load_prices():
    p = pd.read_csv(os.path.join(DATA, F_PRICES), encoding="utf-8-sig")
    p.columns = ["Date", "ULSP_pump", "ULSD_pump", "ULSP_duty", "ULSD_duty", "ULSP_vat", "ULSD_vat"]
    p["Date"] = pd.to_datetime(p["Date"], dayfirst=True).dt.date
    return p[p["Date"] >= dt.date(2020, 1, 6)].sort_values("Date").reset_index(drop=True)


def load_cpi():
    out = {}
    for line in open(os.path.join(DATA, F_CPI), encoding="utf-8-sig"):
        parts = [x.strip('"\n') for x in line.split('","')]
        if len(parts) != 2:
            continue
        try:
            m = dt.datetime.strptime(parts[0].title(), "%Y %b").date()
        except ValueError:
            continue
        if m.year >= 2019:
            out[m] = float(parts[1])
    return out


def load_qep():
    d = pd.read_excel(os.path.join(DATA, F_QEP), sheet_name="3.4.2 (incl CCL)", header=7)
    d.columns = [str(c) for c in d.columns]
    cols = {b: next(c for c in d.columns if c.startswith(f"Electricity: {b} (")) for b in BANDS}
    rows = []
    for _, r in d.iterrows():
        try:
            y = int(str(r["Year"])[:4])
            q = {"1st": 1, "2nd": 2, "3rd": 3, "4th": 4}[str(r["Quarter"]).strip()[:3]]
        except (ValueError, KeyError):
            continue
        if y >= 2019 and pd.notna(r[cols["Small"]]):
            rows.append((y, q, *[float(r[cols[b]]) for b in BANDS]))
    return rows


def load_vansurvey():
    d = pd.read_excel(os.path.join(DATA, F_VANS), engine="odf", sheet_name="VAN0411", header=None)
    r = d[d[0].astype(str).str.strip() == "London"].iloc[0].tolist()
    a = d[d[0].astype(str).str.strip() == "All"].iloc[0].tolist()
    # columns: region | private bn, %, avg | business bn, %, avg | unknown bn, %, avg | all bn, %, avg
    return {"lon_priv": float(r[1]), "lon_bus": float(r[4]), "lon_unk": float(r[7]), "lon_all": float(r[10]),
            "lon_bus_avg": float(r[6]), "lon_all_avg": float(r[12]), "gb_bus_share": float(a[5])}


# ================================================================ styling (as build_diesel_premium.py)
INK, INK_2, INK_MUTED, PANEL, RULE, ACCENT = "1A1A19", "52514E", "8A8983", "F4F4F1", "DCDCD6", "0B4F6C"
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
FMT_DATE, FMT_P, FMT_GBPM, FMT_GBP, FMT_PCT = "dd mmm yyyy", "0.00", "£#,##0.0\"m\"", "£#,##0", "0.0%"
FMT_M = "#,##0.0"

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
        c.alignment = Alignment(horizontal=align, vertical="center" if not wrap else "top", wrap_text=wrap)
    if border:
        c.border = BOX
    return c


def head(ws, row, col0, labels, height=42):
    for i, lab in enumerate(labels):
        c = ws.cell(row, col0 + i, lab)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def title_block(ws, title, subtitle, note=None):
    put(ws, "B2", title, F_TITLE)
    put(ws, "B3", subtitle, F_SUB)
    if note:
        put(ws, "B4", note, F_NOTE)


L = get_column_letter


# ================================================================ build
def build():
    boroughs, uk, desnz_tot = load_subnational()
    dukes = load_dukes()
    traffic = load_traffic()
    fleet = load_fleet()
    prices = load_prices()
    cpi = load_cpi()
    qep = load_qep()
    vans = load_vansurvey()
    latest_week = prices["Date"].max()

    # sheet order: reader-facing first
    s_sum = sheet("Summary", ACCENT, {"A": 2, "B": 62, "C": 22, "D": 95})
    s_sens = sheet("Sensitivity", ACCENT, {"A": 2, "B": 82, "C": 22, "D": 12, "E": 22})
    s_par = sheet("Params", "EDA100", {"A": 2, "B": 52, "C": 18, "D": 14, "E": 90})
    s_vol = sheet("Volumes", "4A3AA7", {"A": 2, "B": 62, **{L(3 + i): 12 for i in range(len(YEARS))}, "K": 70})
    s_calc = sheet("Calc_Weekly", "4A3AA7")
    s_x = sheet("Crosscheck", "4A3AA7", {"A": 2, "B": 64, **{L(3 + i): 12 for i in range(8)}, "K": 60})
    s_sn = sheet("Src_Subnational", "8A8983", {"A": 12, "B": 14, "C": 26, **{L(4 + i): 11 for i in range(6)}})
    s_dk = sheet("Src_DUKES", "8A8983", {"A": 40, **{L(2 + i): 11 for i in range(8)}})
    s_tr = sheet("Src_Traffic", "8A8983", {"A": 8, "B": 18, "C": 18, "D": 18})
    s_fl = sheet("Src_Fleet", "8A8983", {"A": 26, "B": 8, "C": 6, "D": 11, "E": 11, "F": 11, "G": 11})
    s_dp = sheet("Src_DieselPrice", "8A8983", {"A": 13, "B": 11, "C": 9, "D": 7, "E": 12})
    s_cpi = sheet("Src_CPI", "8A8983", {"A": 12, "B": 10})
    s_el = sheet("Src_Elec", "8A8983", {"A": 8, "B": 8, "C": 8, "D": 12, "E": 12, "F": 12, "G": 12, "I": 34, "J": 12, "K": 12, "L": 12, "M": 12})
    s_vs = sheet("Src_VanSurvey", "8A8983", {"A": 2, "B": 60, "C": 14, "D": 60})
    s_src = sheet("Sources", "8A8983", {"A": 2, "B": 100, "C": 70, "D": 50})

    # ------------------------------------------------------------ Src_DieselPrice (rows 7..)
    title_block(s_dp, "DESNZ weekly road fuel prices: diesel", "UK average pump price, Monday each week. "
                "Ex-VAT incl. duty = pump / (1 + VAT) - what a VAT-registered business pays.")
    head(s_dp, 6, 1, ["Date (Monday)", "Diesel pump p/L", "Duty p/L", "VAT %", "Ex-VAT incl. duty p/L"])
    for i, r in prices.iterrows():
        row = 7 + i
        s_dp.cell(row, 1, r["Date"]).number_format = FMT_DATE
        s_dp.cell(row, 2, float(r["ULSD_pump"]))
        s_dp.cell(row, 3, float(r["ULSD_duty"]))
        s_dp.cell(row, 4, float(r["ULSD_vat"]))
        s_dp.cell(row, 5, f"=B{row}/(1+D{row}/100)").number_format = FMT_P
    dp_last = 6 + len(prices)
    DP_D, DP_P = f"Src_DieselPrice!$A$7:$A${dp_last}", f"Src_DieselPrice!$E$7:$E${dp_last}"

    # ------------------------------------------------------------ Src_CPI (rows 7..)
    title_block(s_cpi, "ONS CPI, all items (D7BT, 2015=100)", "Monthly index. Months not yet published are "
                "held at the latest month (see Params).")
    head(s_cpi, 6, 1, ["Month", "CPI"])
    for i, (m, v) in enumerate(sorted(cpi.items())):
        s_cpi.cell(7 + i, 1, m).number_format = "mmm yyyy"
        s_cpi.cell(7 + i, 2, v)
    cpi_last = 6 + len(cpi)
    CPI_M, CPI_V = f"Src_CPI!$A$7:$A${cpi_last}", f"Src_CPI!$B$7:$B${cpi_last}"

    def cpi_at(month_expr):
        return f"IFERROR(INDEX({CPI_V},MATCH({month_expr},{CPI_M},0)),{CPI_REF})"

    def cpi_ratio(month_expr):
        """CPI(month) / CPI(month - 12); latest 12-month ratio where month not yet published."""
        return (f"IFERROR(INDEX({CPI_V},MATCH({month_expr},{CPI_M},0))/"
                f"INDEX({CPI_V},MATCH(EDATE({month_expr},-12),{CPI_M},0)),{CPI_RATIO})")

    # ------------------------------------------------------------ Src_Elec (rows 7..), helper I..M
    title_block(s_el, "DESNZ QEP 3.4.2: non-domestic electricity prices incl. CCL, excl. VAT (p/kWh)",
                "Quarterly. Size bands by annual purchases: Very Small 0-20 MWh, Small 20-499, Small/Medium 500-1,999, "
                "Medium 2,000-19,999. Prices are what suppliers billed, so fixed-contract lags are included.")
    head(s_el, 6, 1, ["Year", "Quarter", "Key", *BANDS])
    for i, (y, q, *vals) in enumerate(qep):
        row = 7 + i
        s_el.cell(row, 1, y)
        s_el.cell(row, 2, q)
        s_el.cell(row, 3, f"=A{row}*10+B{row}")
        for j, v in enumerate(vals):
            s_el.cell(row, 4 + j, v).number_format = FMT_P
    el_last = 6 + len(qep)
    EL_K, EL_V, EL_H = f"Src_Elec!$C$7:$C${el_last}", f"Src_Elec!$D$7:$G${el_last}", "Src_Elec!$D$6:$G$6"
    # latest real y-o-y change per band, used for quarters not yet published (estimate)
    put(s_el, "I6", "Latest published quarter: real y-o-y change (used for unpublished quarters)", F_BOLD, wrap=True)
    s_el.row_dimensions[6].height = 42
    head(s_el, 7, 10, BANDS, height=30)
    put(s_el, "I8", "Latest quarter key")
    put(s_el, "J8", f"=MAX({EL_K})")
    put(s_el, "I9", "CPI month (middle of that quarter)")
    put(s_el, "J9", "=DATE(INT(J8/10),MOD(J8,10)*3-1,1)", fmt="mmm yyyy")
    put(s_el, "I10", "CPI ratio, year on year")
    put(s_el, "J10", "=" + cpi_ratio("J9"), fmt="0.0000")
    put(s_el, "I11", "Latest price, p/kWh")
    put(s_el, "I12", "Same quarter a year earlier, p/kWh")
    put(s_el, "I13", "Real change, p/kWh")
    for j, b in enumerate(BANDS):
        c = L(10 + j)
        put(s_el, f"{c}11", f"=INDEX({EL_V},MATCH($J$8,{EL_K},0),{j + 1})", fmt=FMT_P)
        put(s_el, f"{c}12", f"=INDEX({EL_V},MATCH($J$8-10,{EL_K},0),{j + 1})", fmt=FMT_P)
        put(s_el, f"{c}13", f"={c}11-{c}12*$J$10", F_BOLD, fmt=FMT_P)
    EL_LATEST_D = "Src_Elec!$J$13:$M$13"

    # ------------------------------------------------------------ Src_Subnational
    title_block(s_sn, "DESNZ sub-national road fuel: diesel LGVs in London's 33 boroughs (ktoe)",
                "ktoe on DUKES' gross calorific value basis. Includes the biodiesel blend. Local figures are NOT "
                "normalised to DUKES (methodology p5); electric van-km are removed before fuel is calculated (p10).")
    head(s_sn, 6, 1, ["LA code", "Area", "Borough", *[str(y) for y in SUBNAT_YEARS]])
    for i, (code, b) in enumerate(sorted(boroughs.items(), key=lambda kv: (kv[1]["area"], kv[1]["name"]))):
        row = 7 + i
        s_sn.cell(row, 1, code)
        s_sn.cell(row, 2, b["area"])
        s_sn.cell(row, 3, b["name"])
        for j, y in enumerate(SUBNAT_YEARS):
            s_sn.cell(row, 4 + j, b[y]).number_format = FMT_M
    r_tot = 7 + len(boroughs)            # 40
    put(s_sn, f"C{r_tot}", "London (sum of boroughs)", F_BOLD)
    put(s_sn, f"C{r_tot + 1}", "DESNZ's own Inner + Outer London totals", F_NOTE)
    put(s_sn, f"C{r_tot + 3}", "UK: diesel LGV", F_BOLD)
    put(s_sn, f"C{r_tot + 4}", "UK: bioenergy, all vehicles")
    put(s_sn, f"C{r_tot + 5}", "UK: fuel use, all vehicles")
    for j, y in enumerate(SUBNAT_YEARS):
        c = L(4 + j)
        put(s_sn, f"{c}{r_tot}", f"=SUM({c}7:{c}{r_tot - 1})", F_BOLD, FMT_M)
        put(s_sn, f"{c}{r_tot + 1}", desnz_tot[y], F_NOTE, FMT_M)
        put(s_sn, f"{c}{r_tot + 3}", uk[y]["dlgv"], F_BOLD, FMT_M)
        put(s_sn, f"{c}{r_tot + 4}", uk[y]["bio"], fmt=FMT_M)
        put(s_sn, f"{c}{r_tot + 5}", uk[y]["all"], fmt=FMT_M)
    SN_LON, SN_DESNZ, SN_UK, SN_BIO, SN_ALL = r_tot, r_tot + 1, r_tot + 3, r_tot + 4, r_tot + 5

    def sn_ref(row, y):
        return f"Src_Subnational!${L(4 + SUBNAT_YEARS.index(y))}${row}"

    # ------------------------------------------------------------ Src_DUKES
    title_block(s_dk, "DUKES Annex A: white diesel", "A.1 gross and A.2 net calorific value (GJ/tonne); "
                "A.3 density (litres per tonne). 2026 uses 2025.")
    dk_years = list(range(2019, 2026))
    head(s_dk, 6, 1, ["White diesel", *[str(y) for y in dk_years]])
    for i, (key, lab) in enumerate((("gcv", "Gross CV, GJ/t (A.1)"), ("ncv", "Net CV, GJ/t (A.2)"),
                                    ("lpt", "Litres per tonne (A.3)"))):
        s_dk.cell(7 + i, 1, lab)
        for j, y in enumerate(dk_years):
            s_dk.cell(7 + i, 2 + j, dukes[key][y]).number_format = "0.000"

    def dk_ref(row, y):
        return f"Src_DUKES!${L(2 + dk_years.index(min(y, 2025)))}${row}"

    # ------------------------------------------------------------ Src_Traffic
    title_block(s_tr, "DfT road traffic: LGV vehicle-miles", "London region and GB (sum of regions), all roads.")
    head(s_tr, 6, 1, ["Year", "London LGV miles", "GB LGV miles", "London all motor vehicles"])
    tr_years = sorted(traffic)
    for i, y in enumerate(tr_years):
        s_tr.cell(7 + i, 1, y)
        for j, k in enumerate(("lon_lgv", "gb_lgv", "lon_all")):
            s_tr.cell(7 + i, 2 + j, traffic[y][k]).number_format = "#,##0"
    TR_Y, TR_LON, TR_GB = (f"Src_Traffic!${c}$7:${c}${6 + len(tr_years)}" for c in "ABC")

    # ------------------------------------------------------------ Src_Fleet
    title_block(s_fl, "DfT VEH1103a: UK licensed light goods vehicles by fuel (thousands)",
                "Road-using vehicles, end of quarter. Used only for the fleet-mix roll-forward past 2024.")
    head(s_fl, 6, 1, ["Quarter", "Year", "Q", "Petrol", "Diesel", "Battery electric", "Total"])
    for i, (lab, y, q, pe, di, be, to) in enumerate(fleet):
        for j, v in enumerate((lab, y, q, pe, di, be, to)):
            s_fl.cell(7 + i, 1 + j, v)
    fl_last = 6 + len(fleet)
    FL = {c: f"Src_Fleet!${c}$7:${c}${fl_last}" for c in "BDEFG"}

    # ------------------------------------------------------------ Src_VanSurvey
    title_block(s_vs, "DfT Van Survey 2019-20: London", "VAN0411, van mileage by region of keeper and keepership.")
    rows_vs = [("London: privately kept vans, bn vehicle-miles", vans["lon_priv"]),
               ("London: business-kept vans, bn vehicle-miles", vans["lon_bus"]),
               ("London: keepership unknown, bn vehicle-miles", vans["lon_unk"]),
               ("London: all vans, bn vehicle-miles", vans["lon_all"]),
               ("London: average business-kept van, miles a year", vans["lon_bus_avg"]),
               ("London: average van (all), miles a year", vans["lon_all_avg"]),
               ("GB: business-kept share of known mileage", vans["gb_bus_share"])]
    for i, (lab, v) in enumerate(rows_vs):
        put(s_vs, f"B{6 + i}", lab)
        put(s_vs, f"C{6 + i}", v, fmt="#,##0.000" if v < 100 else "#,##0")
    put(s_vs, "B14", "Business-kept share of London's known van mileage", F_BOLD)
    put(s_vs, "C14", "=C7/(C6+C7)", F_BOLD, FMT_PCT)
    put(s_vs, "D14", "Excludes 'unknown' keepership, as DfT's own percentages do.", F_NOTE)

    # ------------------------------------------------------------ Params
    title_block(s_par, "Parameters", "Yellow cells are inputs. Everything else in the workbook follows from them.",
                "Window dates are week-commencing Mondays (DESNZ price dates).")
    P = {}

    def param(row, key, label, value, fmt=None, note="", inp=True):
        put(s_par, f"B{row}", label)
        put(s_par, f"C{row}", value, F_INPUT if inp else F_BODY, fmt, FILL_INPUT if inp else None, border=True)
        put(s_par, f"E{row}", note, F_NOTE, wrap=False)
        P[key] = f"Params!$C${row}"

    put(s_par, "B6", "The 2026 oil shock", F_H1)
    param(7, "label", "Name", DEFAULTS["label"])
    param(8, "start", "First week", DEFAULTS["start"], FMT_DATE,
          "Same start as UK_Diesel_Premium.xlsx (US/Israeli strikes on Iran).")
    param(9, "end", "Last week", latest_week, FMT_DATE,
          f"Latest DESNZ price week at build time ({latest_week:%d %b %Y}). Any Monday from Jan 2025 works.")
    param(10, "pre_weeks", "Pre-shock baseline: weeks before the shock", DEFAULTS["pre_weeks"], "0",
          "Alternative baseline only. The headline is year-on-year (same week, 364 days earlier), as T&E's EU briefing.")

    put(s_par, "B12", "Diesel volumes", F_H1)
    param(13, "toe_gj", "GJ per tonne of oil equivalent", DEFAULTS["toe_gj"], "0.000", "DUKES convention.", inp=False)
    param(14, "basis", "Calorific basis for ktoe -> tonnes", DEFAULTS["basis"], None,
          "Gross: DUKES energy balances are on a gross basis. Net would add 6.4% to litres (Sensitivity).")
    param(15, "dukes_excess", "DESNZ bottom-up diesel above DUKES (scaled out)", DEFAULTS["dukes_excess"], FMT_PCT,
          "Methodology 2024 p5: national bottom-up diesel 6.9% above DUKES. Local figures aren't normalised; "
          "we divide by 1.069 so London's litres are consistent with diesel actually sold. 0% = as published.")
    param(16, "traffic_growth_2026", "London van traffic 2026 vs 2025", DEFAULTS["traffic_growth_2026"], FMT_PCT,
          "No 2026 traffic data yet: held at the 2025 level.")
    param(17, "ev_vkm_2024", "Electric share of LGV vehicle-km, 2024", DEFAULTS["ev_vkm_2024"], "0.00%",
          "DESNZ methodology 2024 Table 1 (same on major and minor roads). Other years scaled by the UK BEV share of licensed LGVs.")

    put(s_par, "B19", "Electric van counterfactual", F_H1)
    param(20, "evan_kwh_km", "Battery-electric van, kWh/km", DEFAULTS["evan_kwh_km"], "0.00000",
          "DESNZ GHG conversion factors 2026, SECR kWh, van average up to 3.5t (as UK_Diesel_Premium.xlsx).")
    param(21, "evan_uplift", "Extra electricity (charging losses, cold, urban)", DEFAULTS["evan_uplift"], FMT_PCT,
          "0% central; +15% in Sensitivity.")
    param(22, "band", "Depot tariff: QEP size band", DEFAULTS["band"], None,
          "Small = 20-499 MWh a year, a depot charging a handful to a few dozen vans (~7,000-8,000 kWh per van a year at London van mileage).")
    param(23, "public_share", "Share of charging at public rapid chargers", DEFAULTS["public_share"], FMT_PCT,
          "0% central (depot/business tariff). 50% and 100% in Sensitivity.")
    param(24, "pub_rise", "Public rapid: rise vs a year earlier (p/kWh ex-VAT)", DEFAULTS["pub_rise"], FMT_P,
          "Zapmap: 79p Sep 2026 (50kW+ PAYG), ~4% above Sep 2025. (79 - 79/1.04) / 1.2.")
    param(25, "pub_level", "Public rapid price level (p/kWh ex-VAT)", DEFAULTS["pub_level"], FMT_P,
          "Zapmap Sep 2026 79p / 1.2. Running-cost comparison only.")

    put(s_par, "B27", "Who counts as 'companies'", F_H1)
    param(28, "biz_share", "Business-kept share of London van mileage", "=Src_VanSurvey!C14", FMT_PCT,
          "DfT Van Survey 2019-20, VAN0411 (London keepers). Privately kept vans include sole traders.", inp=False)
    param(29, "biz_miles", "Average London business-kept van, miles a year", "=Src_VanSurvey!C10", "#,##0",
          "VAN0411. Used for the per-van figure.", inp=False)

    put(s_par, "B31", "Derived (do not edit)", F_H1)
    st = P["start"]
    param(32, "pre_price", "Pre-shock diesel, ex-VAT p/L (average of the weeks before)",
          f"=AVERAGEIFS({DP_P},{DP_D},\">=\"&({st}-7*{P['pre_weeks']}),{DP_D},\"<\"&{st})", FMT_P, inp=False)
    param(33, "pre_cpi", "CPI of the month before the shock", "=" + cpi_at(f"DATE(YEAR({st}-1),MONTH({st}-1),1)"),
          "0.0", inp=False)
    qk = f"(YEAR({st})*10+ROUNDUP(MONTH({st})/3,0))"
    param(34, "pre_elec", "Pre-shock electricity (quarter before), selected band, p/kWh",
          f"=INDEX({EL_V},MATCH(IF(MOD({qk},10)=1,{qk}-7,{qk}-1),{EL_K},0),MATCH({P['band']},{EL_H},0))", FMT_P, inp=False,
          note="Quarter before the shock's first quarter (Q4 2025 for a March 2026 start).")
    param(35, "pre_elec_cpi", "CPI, middle month of the pre-shock quarter",
          "=" + cpi_at(f"DATE(YEAR({st})-IF(MONTH({st})<=3,1,0),"
                       f"IF(MONTH({st})<=3,11,(ROUNDUP(MONTH({st})/3,0)-1)*3-1),1)"), "0.0", inp=False)
    param(36, "cpi_ref", "CPI reference (latest published month): '2026 prices'", f"=INDEX({CPI_V},COUNT({CPI_V}))", "0.0",
          inp=False, note="Unpublished months are held at this level.")
    param(37, "cpi_ratio_latest", "Latest 12-month CPI ratio", f"=INDEX({CPI_V},COUNT({CPI_V}))/INDEX({CPI_V},COUNT({CPI_V})-12)",
          "0.0000", inp=False, note="Used as the year-on-year ratio for months not yet published.")
    param(38, "cpi_ref_month", "Reference month", f"=INDEX({CPI_M},COUNT({CPI_V}))", "mmm yyyy", inp=False)
    param(39, "elec_latest_d", "Electricity, selected band: latest real y-o-y change (p/kWh)",
          f"=INDEX({EL_LATEST_D},MATCH({P['band']},Src_Elec!$J$7:$M$7,0))", FMT_P, inp=False,
          note="Applied to quarters DESNZ hasn't published yet (ESTIMATE; next QEP 17 Dec 2026).")
    assert P["cpi_ref"] == CPI_REF and P["cpi_ratio_latest"] == CPI_RATIO
    dv = DataValidation(type="list", formula1='"Gross,Net"', allow_blank=False)
    s_par.add_data_validation(dv)
    dv.add("C14")
    dv2 = DataValidation(type="list", formula1='"' + ",".join(BANDS) + '"', allow_blank=False)
    s_par.add_data_validation(dv2)
    dv2.add("C22")

    # ------------------------------------------------------------ Volumes
    title_block(s_vol, "Volumes: London diesel van fuel, van-km and the electric equivalent",
                "DESNZ sub-national diesel LGV (2019-2024, London's 33 boroughs) converted to litres, scaled to DUKES; "
                "2025-26 rolled forward with DfT London van traffic and the UK van fleet mix.",
                "2025 and 2026 are T&E roll-forwards (DESNZ's latest year is 2024), not published data.")
    head(s_vol, 6, 2, ["", *[str(y) for y in YEARS], "How"])
    for j, y in enumerate(YEARS):
        s_vol.cell(6, 3 + j, y)          # numeric header for MATCH
    VC = {y: L(3 + j) for j, y in enumerate(YEARS)}
    VY = f"Volumes!$C$6:${VC[YEARS[-1]]}$6"
    R = {}
    rows = [
        ("traffic", "DfT London LGV traffic, bn vehicle-miles", "0.000",
         lambda y: (f"=INDEX({TR_LON},MATCH({y},{TR_Y},0))/1e9" if y <= max(tr_years)
                    else f"={VC[y - 1]}{{traffic}}*(1+{P['traffic_growth_2026']})"),
         "Src_Traffic; 2026 = 2025 x (1 + Params growth)."),
        ("km", "London LGV traffic, bn vehicle-km", "0.000", lambda y: f"={VC[y]}{{traffic}}*1.609344", "x 1.609344"),
        ("bev", "UK BEV share of licensed LGVs (average of quarters)", "0.00%",
         lambda y: f"=AVERAGEIFS({FL['F']},{FL['B']},{y})/AVERAGEIFS({FL['G']},{FL['B']},{y})",
         "Src_Fleet (VEH1103a). 2026 = Q1-Q2."),
        ("petrol", "UK petrol share of licensed LGVs", "0.00%",
         lambda y: f"=AVERAGEIFS({FL['D']},{FL['B']},{y})/AVERAGEIFS({FL['G']},{FL['B']},{y})", "Src_Fleet."),
        ("ev", "Electric share of LGV vehicle-km", "0.00%",
         lambda y: f"={P['ev_vkm_2024']}*{VC[y]}{{bev}}/${VC[2024]}${{bev}}",
         "DESNZ 2.94% in 2024, scaled by the BEV fleet share (new eVans run more miles than the average van, so vkm share > fleet share)."),
        ("dshare", "Diesel share of LGV vehicle-km", "0.00%", lambda y: f"=1-{VC[y]}{{ev}}-{VC[y]}{{petrol}}",
         "1 - electric - petrol (petrol by fleet share)."),
        ("dkm", "Diesel van-km in London, bn", "0.000", lambda y: f"={VC[y]}{{km}}*{VC[y]}{{dshare}}", ""),
        ("ktoe", "London diesel LGV fuel, ktoe", FMT_M,
         lambda y: (f"={sn_ref(SN_LON, y)}" if y <= 2024 else
                    f"=${VC[2024]}${{ktoe}}*{VC[y]}{{dkm}}/${VC[2024]}${{dkm}}"),
         "Src_Subnational to 2024. 2025-26: 2024 x diesel van-km ratio (traffic and fleet mix) - ESTIMATE."),
        ("gcv", "White diesel gross CV, GJ/t", "0.000", lambda y: f"={dk_ref(7, y)}", "DUKES A.1 (2026 = 2025)."),
        ("ncv", "White diesel net CV, GJ/t", "0.000", lambda y: f"={dk_ref(8, y)}", "DUKES A.2."),
        ("lpt", "White diesel, litres per tonne", "0.0", lambda y: f"={dk_ref(9, y)}", "DUKES A.3."),
        ("lit_pub", "Litres as published (no DUKES scaling), m", FMT_M,
         lambda y: f"={VC[y]}{{ktoe}}*1000*{P['toe_gj']}/IF({P['basis']}=\"Net\",{VC[y]}{{ncv}},{VC[y]}{{gcv}})*{VC[y]}{{lpt}}/1e6",
         "ktoe x 1000 x 41.868 GJ / CV (GJ/t) x litres/t."),
        ("lit", "Litres used (scaled to DUKES), m", FMT_M, lambda y: f"={VC[y]}{{lit_pub}}/(1+{P['dukes_excess']})",
         "/ (1 + 6.9%). Central volume."),
        ("l100", "Implied L/100km (litres / diesel van-km)", "0.00", lambda y: f"={VC[y]}{{lit}}/{VC[y]}{{dkm}}/10",
         "Sense check: DESNZ GHG factor for an average van is 9.95; London's stop-start traffic should be higher."),
        ("kwh", "Electricity if those km were electric, m kWh", FMT_M,
         lambda y: f"={VC[y]}{{dkm}}*1000*{P['evan_kwh_km']}*(1+{P['evan_uplift']})", "Diesel van-km x kWh/km."),
        ("days", "Days in year", "0", lambda y: f"=DATE({y}+1,1,1)-DATE({y},1,1)", ""),
        ("lit_d", "Litres per day, m", "0.0000", lambda y: f"={VC[y]}{{lit}}/{VC[y]}{{days}}", "Spread evenly (no seasonal profile)."),
        ("km_d", "Diesel van-km per day, m", "0.0000", lambda y: f"={VC[y]}{{dkm}}*1000/{VC[y]}{{days}}", ""),
        ("kwh_d", "Electricity per day if electric, m kWh", "0.0000", lambda y: f"={VC[y]}{{kwh}}/{VC[y]}{{days}}", ""),
    ]
    for i, (key, *_r) in enumerate(rows):
        R[key] = 7 + i
    for key, lab, fmt, f, how in rows:
        r = R[key]
        put(s_vol, f"B{r}", lab, F_BOLD if key in ("lit", "kwh") else F_BODY)
        for y in YEARS:
            formula = f(y).format(**R) if "{" in f(y) else f(y)
            c = put(s_vol, f"{VC[y]}{r}", formula, fmt=fmt)
            if y >= 2025 and key in ("ktoe", "lit_pub", "lit", "lit_d", "traffic") and not (key == "traffic" and y == 2025):
                c.fill = FILL_WARN
        put(s_vol, f"K{r}", how, F_NOTE)
    VROW = lambda key: f"Volumes!$C${R[key]}:${VC[YEARS[-1]]}${R[key]}"

    # ------------------------------------------------------------ Calc_Weekly
    title_block(s_calc, "Weekly calculation", "One row per DESNZ price week from Jan 2025. Window flag 1 = inside the "
                "shock window on Params; Summary sums by flag. £m are in 2026 prices (CPI reference month) unless labelled.")
    C = [
        ("wk", "Week commencing", 12, FMT_DATE), ("yr", "Year", 6, "0"), ("win", "In shock window (1 / 0)", 8, "0"),
        ("pd", "Diesel ex-VAT incl. duty, p/L", 10, FMT_P), ("bw", "Same week a year earlier", 12, FMT_DATE),
        ("pb", "Diesel then, p/L", 10, FMT_P), ("mth", "Month", 10, "mmm yyyy"),
        ("cpi", "CPI (latest if unpublished)", 9, "0.0"), ("rat", "CPI ratio vs a year earlier", 9, "0.0000"),
        ("pbr", "Diesel a year earlier, in this week's prices", 11, FMT_P), ("dd", "Diesel rise vs a year earlier, p/L", 11, FMT_P),
        ("ppr", "Pre-shock diesel, in this week's prices", 11, FMT_P), ("ddp", "Diesel rise vs pre-shock, p/L", 11, FMT_P),
        ("lit", "Diesel used by London vans, m L", 10, "0.000"), ("km", "Diesel van-km, m", 10, "0.00"),
        ("kwh", "Electricity if electric, m kWh", 10, "0.000"), ("defl", "To 2026 prices", 9, "0.0000"),
        ("q", "Quarter key", 8, "0"), ("ep", "Electricity, selected band, published p/kWh", 11, FMT_P),
        ("eb", "Same quarter a year earlier, p/kWh", 11, FMT_P), ("est", "Electricity price estimated?", 10, None),
        ("epe", "Electricity price used, p/kWh", 11, FMT_P), ("de", "Electricity rise vs a year earlier (real), p/kWh", 11, FMT_P),
        ("dep", "Electricity rise vs pre-shock quarter (real), p/kWh", 11, FMT_P), ("dpub", "Public rapid rise, p/kWh", 9, FMT_P),
        ("prem_d", "Extra diesel spend, £m", 10, "0.000"), ("prem_dp", "Extra diesel spend vs pre-shock, £m", 10, "0.000"),
        ("prem_e", "Extra electricity cost if electric, £m", 10, "0.000"), ("prem_ep", "Same, vs pre-shock, £m", 10, "0.000"),
        ("net", "Net saving had vans been electric, £m", 11, "0.000"), ("netp", "Net saving, pre-shock baseline, £m", 11, "0.000"),
        ("net_nom", "Net saving, money of the day, £m", 11, "0.000"),
        ("bill_d", "Diesel bill, £m", 10, "0.000"), ("bill_e", "Electricity bill if electric, £m", 10, "0.000"),
        ("gap", "Running-cost gap, £m", 10, "0.000"),
        ("e_dep", "Elec. premium: depot, selected band, £m", 10, "0.000"), ("e_pub", "Elec. premium: all public, £m", 10, "0.000"),
        ("e_vs", "Elec. premium: depot, Very Small band, £m", 10, "0.000"), ("e_sm", "Elec. premium: depot, Small/Medium band, £m", 10, "0.000"),
        ("e_dep_p", "Elec. premium: depot vs pre-shock, £m", 10, "0.000"), ("e_pub_lvl", "Elec. bill: all public, £m", 10, "0.000"),
    ]
    K = {k: L(1 + i) for i, (k, *_r) in enumerate(C)}
    head(s_calc, 6, 1, [c[1] for c in C], height=70)
    for k, _lab, w, _f in C:
        s_calc.column_dimensions[K[k]].width = w
    s_calc.freeze_panes = "B7"
    weeks = []
    d = CALC_START
    while d <= latest_week:
        weeks.append(d)
        d += dt.timedelta(days=7)
    s = P["public_share"]
    for i, w in enumerate(weeks):
        r = 7 + i
        g = {k: f"{K[k]}{r}" for k in K}
        f = {
            "wk": w,
            "yr": f"=YEAR({g['wk']})",
            "win": f"=IF(AND({g['wk']}>={P['start']},{g['wk']}<={P['end']}),1,0)",
            "pd": f"=INDEX({DP_P},MATCH({g['wk']},{DP_D},0))",
            "bw": f"={g['wk']}-364",
            "pb": f"=INDEX({DP_P},MATCH({g['bw']},{DP_D},0))",
            "mth": f"=DATE({g['yr']},MONTH({g['wk']}),1)",
            "cpi": "=" + cpi_at(g["mth"]),
            "rat": "=" + cpi_ratio(g["mth"]),
            "pbr": f"={g['pb']}*{g['rat']}",
            "dd": f"={g['pd']}-{g['pbr']}",
            "ppr": f"=IF({g['win']}=1,{P['pre_price']}*{g['cpi']}/{P['pre_cpi']},0)",
            "ddp": f"=IF({g['win']}=0,0,{g['pd']}-{g['ppr']})",
            "lit": f"=INDEX({VROW('lit_d')},MATCH({g['yr']},{VY},0))*7",
            "km": f"=INDEX({VROW('km_d')},MATCH({g['yr']},{VY},0))*7",
            "kwh": f"=INDEX({VROW('kwh_d')},MATCH({g['yr']},{VY},0))*7",
            "defl": f"={P['cpi_ref']}/{g['cpi']}",
            "q": f"={g['yr']}*10+ROUNDUP(MONTH({g['wk']})/3,0)",
            "ep": f"=IFERROR(INDEX({EL_V},MATCH({g['q']},{EL_K},0),MATCH({P['band']},{EL_H},0)),\"\")",
            "eb": f"=INDEX({EL_V},MATCH({g['q']}-10,{EL_K},0),MATCH({P['band']},{EL_H},0))",
            "est": f"=ISERROR(MATCH({g['q']},{EL_K},0))",
            "epe": f"=IF({g['est']},{g['eb']}*{g['rat']}+{P['elec_latest_d']},{g['ep']})",
            "de": f"={g['epe']}-{g['eb']}*{g['rat']}",
            "dep": f"=IF({g['win']}=1,{g['epe']}-{P['pre_elec']}*{g['cpi']}/{P['pre_elec_cpi']},0)",
            "dpub": f"=IF({g['win']}=1,{P['pub_rise']},0)",
            "prem_d": f"={g['lit']}*{g['dd']}/100*{g['defl']}",
            "prem_dp": f"={g['lit']}*{g['ddp']}/100*{g['defl']}",
            "prem_e": f"={g['kwh']}*((1-{s})*{g['de']}+{s}*{g['dpub']})/100*{g['defl']}",
            "prem_ep": f"={g['kwh']}*((1-{s})*{g['dep']}+{s}*{g['dpub']})/100*{g['defl']}",
            "net": f"={g['prem_d']}-{g['prem_e']}",
            "netp": f"={g['prem_dp']}-{g['prem_ep']}",
            "net_nom": f"={g['net']}/{g['defl']}",
            "bill_d": f"={g['lit']}*{g['pd']}/100*{g['defl']}",
            "bill_e": f"={g['kwh']}*((1-{s})*{g['epe']}+{s}*IF({g['win']}=1,{P['pub_level']},0))/100*{g['defl']}",
            "gap": f"={g['bill_d']}-{g['bill_e']}",
            "e_dep": f"={g['kwh']}*{g['de']}/100*{g['defl']}",
            "e_pub": f"={g['kwh']}*{g['dpub']}/100*{g['defl']}",
            "e_vs": (f"={g['kwh']}*IFERROR(INDEX({EL_V},MATCH({g['q']},{EL_K},0),1)-INDEX({EL_V},MATCH({g['q']}-10,{EL_K},0),1)*{g['rat']},"
                     f"Src_Elec!$J$13)/100*{g['defl']}"),
            "e_sm": (f"={g['kwh']}*IFERROR(INDEX({EL_V},MATCH({g['q']},{EL_K},0),3)-INDEX({EL_V},MATCH({g['q']}-10,{EL_K},0),3)*{g['rat']},"
                     f"Src_Elec!$L$13)/100*{g['defl']}"),
            "e_dep_p": f"={g['kwh']}*{g['dep']}/100*{g['defl']}",
            "e_pub_lvl": f"={g['kwh']}*IF({g['win']}=1,{P['pub_level']},0)/100*{g['defl']}",
        }
        for j, (k, _lab, _w, fmt) in enumerate(C):
            c = s_calc.cell(r, j + 1, f[k])
            if fmt:
                c.number_format = fmt
    c_last = 6 + len(weeks)
    COL = lambda k: f"Calc_Weekly!${K[k]}$7:${K[k]}${c_last}"
    WIN = COL("win")

    # ------------------------------------------------------------ Summary
    title_block(s_sum, "London's vans and the 2026 oil shock",
                "What London's diesel vans have paid in extra fuel since the 2026 oil shock began, and how much of it they "
                "would have avoided had they been electric. £m in 2026 prices (CPI, latest month), ex-VAT.",
                "Volumes: DESNZ local-authority road fuel model (London's 33 boroughs), scaled to DUKES. Prices: DESNZ "
                "weekly pump prices; DESNZ QEP non-domestic electricity. Standalone: never mix with Dataforce figures.")
    BB = {}
    bb_rows = [("weeks", "Weeks in window"), ("lit", "Diesel used, m litres"), ("km", "Diesel van-km, m"),
               ("kwh", "Electricity if electric, m kWh"), ("prem_d", "Extra diesel spend, £m"),
               ("prem_dp", "Extra diesel spend vs pre-shock, £m"), ("prem_e", "Extra electricity cost, £m"),
               ("prem_ep", "Extra electricity cost vs pre-shock, £m"), ("net", "Net saving, £m"),
               ("netp", "Net saving, pre-shock baseline, £m"), ("net_nom", "Net saving, money of the day, £m"),
               ("bill_d", "Diesel bill, £m"), ("bill_e", "Electricity bill if electric, £m"),
               ("gap", "Running-cost gap, £m"), ("e_dep", "Elec. premium depot (selected band), £m"),
               ("e_pub", "Elec. premium all public, £m"), ("e_vs", "Elec. premium depot Very Small, £m"),
               ("e_sm", "Elec. premium depot Small/Medium, £m"), ("e_dep_p", "Elec. premium depot vs pre-shock, £m"),
               ("e_pub_lvl", "Elec. bill all public, £m"), ("prem_e_est", "of which electricity on estimated quarters, £m"),
               ("dd_avg", "Average diesel rise vs a year earlier, p/L (money of each week)"),
               ("de_avg", "Average electricity rise vs a year earlier, p/kWh"),
               ("prem_d_nom", "Extra diesel spend, money of the day, £m")]
    r0 = BB_ROW0
    put(s_sum, f"B{r0 - 2}", "Building blocks (sums over the window, from Calc_Weekly)", F_H1)
    head(s_sum, r0 - 1, 2, ["", "Value"], height=20)
    for i, (key, lab) in enumerate(bb_rows):
        r = r0 + i
        BB[key] = r
        put(s_sum, f"B{r}", lab)
        fml = {"weeks": f"=COUNTIF({WIN},1)",
               "prem_e_est": f"=SUMIFS({COL('prem_e')},{WIN},1,{COL('est')},TRUE)",
               "dd_avg": f"=AVERAGEIFS({COL('dd')},{WIN},1)",
               "de_avg": f"=AVERAGEIFS({COL('de')},{WIN},1)",
               "prem_d_nom": f"=SUMPRODUCT(({WIN}=1)*{COL('prem_d')}/{COL('defl')})"}.get(key)
        put(s_sum, f"C{r}", fml or f"=SUMIFS({COL(key)},{WIN},1)", fmt="0.00")
    b = lambda key: f"$C${BB[key]}"
    biz = P["biz_share"]

    put(s_sum, "B6", "Headline", F_H1)
    put(s_sum, "B7", f'="If London\'s businesses had run electric vans charged on a business electricity tariff, they would '
                     f'have saved about £"&TEXT(C21,"#,##0")&"m on fuel since the 2026 oil shock began ("&TEXT({P["start"]},"d mmmm")&'
                     f'" to "&TEXT({P["end"]}+6,"d mmmm yyyy")&", 2026 prices): about £"&TEXT(C22,"#,##0")&" per van. '
                     f'Across all of London\'s vans, including privately kept ones, it is £"&TEXT(C20,"#,##0")&"m."',
        F_BOLD, wrap=True)
    s_sum.merge_cells("B7:D8")
    s_sum.row_dimensions[7].height = 30
    s_sum.row_dimensions[8].height = 30
    put(s_sum, "B9", f'="London\'s diesel vans paid £"&TEXT(C18,"#,##0")&"m more for fuel than in the same weeks a year earlier. '
                     f'Electric vans would have paid "&IF(C19<0,"£"&TEXT(-C19,"#,##0")&"m LESS for electricity: non-domestic '
                     f'electricity was slightly cheaper in real terms than a year earlier.","£"&TEXT(C19,"#,##0")&"m more for electricity.")&'
                     f'" Changing any one assumption keeps the business-kept figure between "&C26&"; all the pessimistic '
                     f'ones at once give £"&TEXT(Sensitivity!E18,"#,##0")&"m."',
        F_NOTE, wrap=True)
    s_sum.merge_cells("B9:D10")
    head(s_sum, 12, 2, ["", "2026", "Note"], height=22)
    put(s_sum, "C12", f"={P['label']}", F_HDR, fill=FILL_HDR, align="center")
    tbl = [
        (13, "Window (weeks commencing)", f'=TEXT({P["start"]},"d mmm yy")&" - "&TEXT({P["end"]},"d mmm yy")', None, "Params."),
        (14, "Weeks", f"={b('weeks')}", "0", ""),
        (15, "Diesel used by London's vans, m litres", f"={b('lit')}", FMT_M,
         "DESNZ local-authority model, 2024 rolled forward to 2026 (estimate)."),
        (16, "Average diesel rise vs a year earlier, p/L ex-VAT", f"={b('dd_avg')}", FMT_P,
         "Real terms (year-earlier price uprated by CPI), money of each week."),
        (17, "Average electricity rise vs a year earlier, p/kWh", f"={b('de_avg')}", FMT_P,
         "Depot tariff, QEP band on Params, incl. CCL, ex-VAT."),
        (18, "Extra diesel spend, all London vans, £m", f"={b('prem_d')}", FMT_GBPM, "What the shock has cost London's diesel vans."),
        (19, "Extra electricity cost had they been electric, £m", f"={b('prem_e')}", FMT_GBPM, "Same van-km, electric."),
        (20, "Net saving had they been electric: all London vans, £m", "=C18-C19", FMT_GBPM,
         "Upper figure: includes privately kept vans."),
        (21, "Net saving: business-kept vans ('companies'), £m", f"=C20*{biz}", FMT_GBPM,
         "HEADLINE. x business-kept share of London van mileage (Van Survey)."),
        (22, "Per average London business van, £", f"=C20/{b('km')}*{P['biz_miles']}*1.609344*C14*7/365", FMT_GBP,
         "Net saving per van-km x 15,884 miles a year, pro rata to the window."),
        (23, "Per day, business-kept vans, £m", "=C21/(C14*7)", "£0.00\"m\"", ""),
        (25, "Range", None, None, None),
        (26, "Business-kept vans, across the single-assumption sensitivities", "=Sensitivity!E20", None,
         "Sensitivity rows 7-17: baseline, volumes, tariff band, public charging, eVan efficiency, prices basis."),
        (28, "Alternative baseline: rise since just before the shock", None, None, None),
        (29, "Net saving, business-kept vans, pre-shock baseline, £m", f"={b('netp')}*{biz}", FMT_GBPM,
         "Diesel vs the 4 weeks before; electricity vs Q4 2025."),
        (31, "Money of the day (not uprated to 2026 prices)", None, None, None),
        (32, "Net saving, business-kept vans, money of the day, £m", f"={b('net_nom')}*{biz}", FMT_GBPM, ""),
        (34, "Running costs during the shock (context, not the shock effect)", None, None, None),
        (35, "Diesel bill, all London vans, £m", f"={b('bill_d')}", FMT_GBPM, "Ex-VAT, incl. duty."),
        (36, "Electricity bill had they been electric, £m", f"={b('bill_e')}", FMT_GBPM,
         "Depot tariff incl. CCL, ex-VAT. No charger or vehicle costs."),
        (37, "Fuel-bill gap, business-kept vans, £m", f"=(C35-C36)*{biz}", FMT_GBPM,
         "Energy only - NOT a total-cost-of-ownership saving."),
        (39, "Estimates inside the figures", None, None, None),
        (40, "Electricity premium on unpublished QEP quarters, £m", f"={b('prem_e_est')}", FMT_GBPM,
         "2026 Q3-Q4: latest published real y-o-y change (Q2 2026) carried forward."),
        (41, "Diesel volume basis", "2024 rolled forward", None,
         "DESNZ's latest year is 2024; 2025-26 scaled by DfT London van traffic and the UK van fleet mix (estimate)."),
    ]
    for row, lab, val, fmt, note in tbl:
        is_hdr = val is None
        put(s_sum, f"B{row}", lab, F_H1 if is_hdr else (F_BOLD if row in (20, 21) else F_BODY))
        if val is not None:
            put(s_sum, f"C{row}", val, F_BOLD if row in (20, 21, 26) else F_BODY, fmt, FILL_PANEL if row == 21 else None,
                align="right", border=True)
        if note:
            put(s_sum, f"D{row}", note, F_NOTE)
    put(s_sum, "B43", "Rules", F_H1)
    put(s_sum, "B44", "Mileage-based arithmetic on official statistics, not measured London fuel sales. Quote as 'about £Xm' "
        "and give the window ('since March'). Say 'business-kept vans' (or 'London's businesses') and 'charged on a business "
        "tariff'. The 2026 volumes are rolled forward from DESNZ's 2024 figures and part of the electricity price is "
        "estimated - say so.", F_NOTE, wrap=True)
    s_sum.merge_cells("B44:D45")
    s_sum.row_dimensions[44].height = 28

    # ------------------------------------------------------------ Sensitivity
    title_block(s_sens, "Sensitivity: net saving had London's vans been electric (2026 shock)",
                "Each row changes one assumption from the central case. £m, 2026 prices.")
    head(s_sens, 6, 2, ["Case", "All London vans", "vs central", "Business-kept vans"], height=30)
    sb = lambda key: f"Summary!$C${BB[key]}"
    v26 = f"Volumes!${VC[2026]}"
    sens = [
        ("Central (year-on-year, DESNZ volumes scaled to DUKES, depot Small band)", f"={sb('net')}"),
        ("Pre-shock baseline (rise since the 4 weeks / the quarter before the shock)", f"={sb('netp')}"),
        ("Volumes as DESNZ publishes them (no scaling to DUKES, +6.9%)",
         f"={sb('prem_d')}*(1+{P['dukes_excess']})-{sb('prem_e')}"),
        ("Net calorific basis for ktoe -> litres (+6.4%)", f"={sb('prem_d')}*{v26}${R['gcv']}/{v26}${R['ncv']}-{sb('prem_e')}"),
        ("Volumes from mileage instead: DfT diesel van-km x 9.95 L/100km (DESNZ GHG average van)",
         f"={sb('prem_d')}*({v26}${R['dkm']}*{DEFAULTS['ghg_l100']:.6f}*10/{v26}${R['lit']})-{sb('prem_e')}"),
        ("Depot tariff: Very Small band (0-20 MWh)", f"={sb('prem_d')}-{sb('e_vs')}"),
        ("Depot tariff: Small/Medium band (500-1,999 MWh)", f"={sb('prem_d')}-{sb('e_sm')}"),
        ("Half the charging at public rapid chargers", f"={sb('prem_d')}-(0.5*{sb('e_dep')}+0.5*{sb('e_pub')})"),
        ("All charging at public rapid chargers", f"={sb('prem_d')}-{sb('e_pub')}"),
        ("eVan uses 15% more electricity", f"={sb('prem_d')}-1.15*{sb('prem_e')}"),
        ("Money of the day (not uprated to 2026 prices)", f"={sb('net_nom')}"),
        ("LOW CASE: lower of the two baselines + all public charging + 15% more electricity",
         f"=MIN({sb('prem_d')},{sb('prem_dp')})-1.15*{sb('e_pub')}"),
        ("HIGH CASE: volumes as published + net CV basis",
         f"={sb('prem_d')}*(1+{P['dukes_excess']})*{v26}${R['gcv']}/{v26}${R['ncv']}-{sb('prem_e')}"),
    ]
    for i, (lab, fml) in enumerate(sens):
        r = 7 + i
        put(s_sens, f"B{r}", lab, F_BOLD if i in (0, 11, 12) else F_BODY)
        put(s_sens, f"C{r}", fml, fmt=FMT_GBPM, border=True)
        put(s_sens, f"D{r}", f"=C{r}/$C$7-1", fmt="+0%;-0%;0%", border=True)
        put(s_sens, f"E{r}", f"=C{r}*{biz}", F_BOLD, FMT_GBPM, border=True)
    r_rng = 7 + len(sens)
    assert r_rng == 20
    put(s_sens, f"B{r_rng}", "Range across the single-assumption rows (rows 7-17)", F_BOLD)
    for c in "CE":
        put(s_sens, f"{c}{r_rng}", f'=TEXT(MIN({c}7:{c}17),"£#,##0")&"m and "&TEXT(MAX({c}7:{c}17),"£#,##0")&"m"', F_BOLD,
            align="right", border=True)
    put(s_sens, "B22", "Rows 3-5 change diesel volumes only; the electric van-km come from DfT traffic and do not move. "
        "Public charging prices (Zapmap PAYG) are spot readings, not a full series.", F_NOTE, wrap=True)
    s_sens.merge_cells("B22:E23")

    # ------------------------------------------------------------ Crosscheck
    title_block(s_x, "Cross-checks on the volumes", "Independent routes to London van diesel. None of these feeds the headline.")
    v = lambda y: f"Volumes!${VC[y]}"
    head(s_x, 6, 2, ["Check", *[str(y) for y in SUBNAT_YEARS]], height=22)
    XC = {y: L(3 + i) for i, y in enumerate(SUBNAT_YEARS)}
    xrows = [
        ("Implied London L/100km (DESNZ litres scaled to DUKES / DfT diesel van-km)", lambda y: f"={v(y)}${R['l100']}", "0.00"),
        ("DESNZ GHG average van, L/100km", lambda y: f"={DEFAULTS['ghg_l100']:.6f}", "0.00"),
        ("London share of UK diesel LGV fuel (DESNZ)", lambda y: f"={sn_ref(SN_LON, y)}/{sn_ref(SN_UK, y)}", FMT_PCT),
        ("London share of GB LGV traffic (DfT)",
         lambda y: f"=INDEX({TR_LON},MATCH({y},{TR_Y},0))/INDEX({TR_GB},MATCH({y},{TR_Y},0))", FMT_PCT),
        ("Mileage route: DfT diesel van-km x 9.95 L/100km, m litres", lambda y: f"={v(y)}${R['dkm']}*{DEFAULTS['ghg_l100']:.6f}*10", FMT_M),
        ("Central route: DESNZ litres scaled to DUKES, m litres", lambda y: f"={v(y)}${R['lit']}", FMT_M),
        ("Mileage route / central route", lambda y: f"={XC[y]}11/{XC[y]}12", FMT_PCT),
        ("Borough sum minus DESNZ's own Inner + Outer totals, ktoe (should be 0)",
         lambda y: f"={sn_ref(SN_LON, y)}-{sn_ref(SN_DESNZ, y)}", "0.000"),
    ]
    for i, (lab, fn, fmt) in enumerate(xrows):
        r = 7 + i
        put(s_x, f"B{r}", lab)
        for y in SUBNAT_YEARS:
            put(s_x, f"{XC[y]}{r}", fn(y), fmt=fmt)
    put(s_x, "B17", "ECUK reconciliation, 2023: UK diesel LGVs", F_H1)
    ec = [
        ("DESNZ sub-national UK diesel LGV, ktoe", f"={sn_ref(SN_UK, 2023)}", FMT_M),
        ("-> thousand tonnes (gross CV)", f"=C18*{P['toe_gj']}/{dk_ref(7, 2023)}", FMT_M),
        ("Bioenergy share of all road fuel, UK", f"={sn_ref(SN_BIO, 2023)}/{sn_ref(SN_ALL, 2023)}", FMT_PCT),
        ("Fossil, scaled to DUKES, kt", f"=C19*(1-C20)/(1+{P['dukes_excess']})", FMT_M),
        ("ECUK 2025 Table C8, LGV white diesel 2023, kt", DEFAULTS["ecuk_lgv_2023_kt"], FMT_M),
        ("Difference", "=C21/C22-1", "+0.0%;-0.0%"),
    ]
    for i, (lab, fml, fmt) in enumerate(ec):
        put(s_x, f"B{18 + i}", lab, F_BOLD if i == 5 else F_BODY)
        put(s_x, f"C{18 + i}", fml, F_BOLD if i == 5 else F_BODY, fmt)
    put(s_x, "D23", "Within ~3% supports the gross-CV conversion and the DUKES scaling (a net-CV basis would put it ~9% out).", F_NOTE)
    put(s_x, "B25", "Reading", F_H1)
    put(s_x, "B26", "From 2021 on, London's implied fuel use (DESNZ litres scaled to DUKES, over DfT diesel van-km) sits "
        "within ~2% of the DESNZ GHG average van, so the mileage route and the central route agree closely. DESNZ's model "
        "uses speed-dependent (COPERT 5.8) fuel curves by London area type; the scaling to DUKES (-6.5%) roughly offsets "
        "London's congestion uplift. 2019-20 sit higher (DESNZ revised its petrol/diesel van split from 2015 on). "
        "The mileage route is a Sensitivity row.", F_NOTE, wrap=True)
    s_x.merge_cells("B26:J28")

    # ------------------------------------------------------------ Sources
    title_block(s_src, "Sources", "Files saved in data/london_vans/ unless no file is listed.")
    head(s_src, 6, 2, ["Source", "URL", "Local file"], height=20)
    for i, (lab, url, fn) in enumerate(SOURCES):
        put(s_src, f"B{7 + i}", lab, wrap=True)
        put(s_src, f"C{7 + i}", url, F_NOTE)
        put(s_src, f"D{7 + i}", fn, F_NOTE)
        s_src.row_dimensions[7 + i].height = 28

    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 90
    wb.active = 0
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT}  ({len(weeks)} weeks, latest {latest_week}, CPI to {max(cpi):%b %Y}, QEP to "
          f"{qep[-1][0]} Q{qep[-1][1]})")
    return {"SUM_ROWS": BB, "VOL_ROWS": R, "CALC_COLS": K, "PARAMS": P}


if __name__ == "__main__":
    build()
