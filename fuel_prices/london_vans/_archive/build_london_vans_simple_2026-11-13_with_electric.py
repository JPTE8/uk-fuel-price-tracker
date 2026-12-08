"""Build fuel_prices/london_vans/London_Van_Fuel_Shocks_Simple.xlsx: the easy-to-follow, live-formula version of
the London vans / 2026 oil shock analysis (user's request 2026-11-03: "clear inputs and
calculation and sources").

2026-11-11 (user: "make the simple model easier to follow for a reviewer", "does there need to be that many
variables?"): the main path is cut to the inputs that matter (34 inputs + 41 sums -> 16 + 24).
  - 2024 London diesel is used for 2026 as it stands. The old roll-forward (DfT traffic, electric and petrol van
    shares, 9 inputs + 8 sums) moved it by +0.3%: traffic growth and electric uptake almost cancel.
  - Electric-van km = litres / the DESNZ average van fuel use (9.95 L/100km), not DfT traffic x fleet shares.
  - ktoe -> litres is one row (DUKES: 41.868 / 45.76 x 1,202).
  - Inputs used only by what-if tests (pre-shock baseline, public charging, net calorific value) live on the
    Sensitivity tab. Sensitivity keeps the six tests that matter + the low case; the small ones are listed with
    their live effect.
  - The Electricity tab is Part A of the Weekly tab. Data_Fleet is gone.
  - Fixed: a note cell starting with '=' showed #NAME? (Step_by_step C16 in the old layout).
Headline £75.4m -> £75.0m. Previous version: fuel_prices/london_vans/_archive/ (workbook + this script, 6 Nov).

Tabs: Step_by_step (one page, ten rows, live links) -> Read_me -> Workings (each step: its inputs, then its sums) ->
Sensitivity -> Weekly -> Checks -> Sources -> Data_ tabs. Every number on Workings is a formula back to an input above
it or a Data_ tab.

stdlib + openpyxl only (pandas is blocked by app control on this machine, so the original
build_london_vans.py can no longer run here). Inputs:
  - DESNZ weekly road fuel prices and ONS CPI: read fresh from data/london_vans/ (newest files).
  - Everything else (DESNZ sub-national borough fuel, DUKES, QEP 3.4.2, Van Survey): the values the original
    build extracted from the raw files, read from London_Van_Fuel_Shocks.xlsx's Src_ sheets. The sub-national
    2024 sheet and QEP are re-read from the raw xlsx files here and must match.

    uv run --no-project --with openpyxl --with pywin32 python scripts/build_london_vans_simple.py --check

--check opens the file in a hidden Excel, recalculates, saves (so the values are cached) and
compares every Checks row with the Python re-derivation below.
"""
import csv
import datetime as dt
import glob
import os
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "london_vans")
OLD = os.path.join(ROOT, "fuel_prices/london_vans/London_Van_Fuel_Shocks.xlsx")
OUT = os.environ.get("LV_OUT") or os.path.join(ROOT, "fuel_prices/london_vans/London_Van_Fuel_Shocks_Simple.xlsx")

SHEET = "Workings"         # every input and sum (was Step_by_step until 2026-11-11; Step_by_step is now the short page)
BANDS = ["Very Small", "Small", "Small/Medium", "Medium"]
START = dt.date(2026, 3, 2)
END_DEFAULT = dt.date(2026, 10, 26)     # last week counted (w/c 26 Oct = to 1 Nov), as in the 6 Nov version
TODAY = dt.date(2026, 11, 11)
K1 = 1.609344                           # km in a mile
GHG_VAN = (0.25716, 2.58354)            # DESNZ GHG 2026: diesel van kg CO2e/km, diesel kg CO2e/litre
EVAN_KWH_KM = 0.32519                   # DESNZ GHG 2026: battery-electric van, average
DUKES_EXCESS = 0.069                    # DESNZ sub-national methodology 2024, p5
TOE_GJ = 41.868

# DfT Van Survey 2019-20, transcribed (the .ods can't be read without pandas). Added 2026-11-06 after Clean Cities
# said 75% (business-KEPT miles) may be too low: some vans kept by individuals are also mainly used for work.
# NB the Van Survey counts sole traders as BUSINESS-kept (main report p5), so they are already in the 75%.
# (main use, counts as work?, London private share, London business share  [VAN0404, share of vans],
#  GB private avg miles, GB business avg miles  [VAN0211])
VAN_USE = [
    ("Carrying equipment, tools, materials to provide a service", True, 0.424, 0.697, 9991.650, 16781.570),
    ("Delivery/collection of goods", True, 0.090, 0.261, 14591.569, 22048.235),
    ("Providing transport to others", True, 0.005, 0.023, 6884.496, 20206.415),
    ("Private/domestic use, including travel to work", False, 0.288, 0.014, 6947.544, 11334.022),
    ("Recreation, leisure and holidays", False, 0.193, 0.004, 4433.353, 10001.552),
]


def newest(pattern):
    files = sorted(glob.glob(os.path.join(DATA, pattern)), key=os.path.getmtime)
    return files[-1]


F_PRICES = newest("weekly_road_fuel_prices_2018-2026*.csv")
F_CPI = newest("ons_cpi_d7bt*.csv")


# ================================================================ load
def load_prices():
    out = []
    with open(F_PRICES, encoding="utf-8-sig") as f:
        r = csv.reader(f)
        next(r)
        for row in r:
            d = dt.datetime.strptime(row[0], "%d/%m/%Y").date()
            if d >= dt.date(2024, 1, 1):
                out.append((d, float(row[2]), float(row[4]), float(row[6])))   # date, ULSD pump, duty, VAT %
    return sorted(out)


def load_cpi():
    out = {}
    for line in open(F_CPI, encoding="utf-8-sig"):
        parts = [x.strip('"\n') for x in line.split('","')]
        if len(parts) != 2:
            continue
        try:
            m = dt.datetime.strptime(parts[0].title(), "%Y %b").date()
        except ValueError:
            continue
        if m.year >= 2023:
            out[m] = float(parts[1])
    return out


def load_old():
    """Static inputs as the original (checked) build extracted them."""
    wb = load_workbook(OLD, data_only=True)
    sn = wb["Src_Subnational"]
    boroughs = [(r[0], r[1], r[2], r[8]) for r in sn.iter_rows(min_row=7, max_row=39, values_only=True)]
    desnz_lon_2024 = sn["I41"].value
    dk = wb["Src_DUKES"]
    dukes = {"gcv": dk["H7"].value, "ncv": dk["H8"].value, "lpt": dk["H9"].value}   # 2025 = latest DUKES year
    assert dk["H6"].value == "2025"
    tr = {r[0]: r[1] for r in wb["Src_Traffic"].iter_rows(min_row=7, values_only=True) if r[0]}
    qep = [(r[0], r[1], *r[3:7]) for r in wb["Src_Elec"].iter_rows(min_row=7, max_row=60, max_col=7, values_only=True)
           if isinstance(r[0], int) and r[0] >= 2024]
    vs = wb["Src_VanSurvey"]
    vans = {"priv": vs["C6"].value, "bus": vs["C7"].value, "bus_avg": vs["C10"].value}
    return boroughs, desnz_lon_2024, dukes, tr, qep, vans


def verify_raw(boroughs, qep):
    """Re-read the two raw xlsx files directly and confirm the extracted values."""
    sw = load_workbook(os.path.join(DATA, "subnational-road-transport-fuel-consumption-tables-2005-2024.xlsx"),
                       read_only=True, data_only=True)["2024"]
    rows = list(sw.iter_rows(values_only=True))
    hdr = [str(c).replace("\n", "").strip() if c else "" for c in rows[3]]
    ic, idl = hdr.index("Local Authority Code"), hdr.index("Diesel LGV total")
    raw = {r[ic]: r[idl] for r in rows[4:] if r[ic] and str(r[ic]).startswith("E09")}
    assert len(raw) == 33
    for code, _a, _n, v in boroughs:
        assert abs(raw[code] - v) < 1e-9, code
    qw = load_workbook(os.path.join(DATA, "table_341.xlsx"), read_only=True, data_only=True)["3.4.2 (incl CCL)"]
    qrows = list(qw.iter_rows(values_only=True))
    h = [str(c) if c else "" for c in qrows[7]]
    cs = next(i for i, c in enumerate(h) if c.startswith("Electricity: Small ("))
    latest = [r for r in qrows[8:] if r[0] and str(r[0])[:4].isdigit() and isinstance(r[cs], (int, float))][-1]
    assert int(str(latest[0])[:4]) == qep[-1][0] and abs(latest[cs] - qep[-1][3]) < 1e-9, (latest, qep[-1])


# ================================================================ Python re-derivation (for Checks)
def derive(prices, cpi, boroughs, dukes, qep, vans, tr, end):
    P = {d: pump / (1 + vat / 100) for d, pump, _duty, vat in prices}
    ref = max(cpi)
    ratio_latest = cpi[ref] / cpi[dt.date(ref.year - 1, ref.month, 1)]
    cpi_at = lambda m: cpi.get(m, cpi[ref])

    def ratio(m):
        return cpi[m] / cpi[dt.date(m.year - 1, m.month, 1)] if m in cpi else ratio_latest

    ktoe = sum(b[3] for b in boroughs)
    l_per_ktoe = TOE_GJ / dukes["gcv"] * dukes["lpt"] / 1000            # million litres per ktoe
    lit = ktoe * l_per_ktoe / (1 + DUKES_EXCESS)                        # m litres a year
    l100 = GHG_VAN[0] / GHG_VAN[1] * 100
    km = lit / l100 * 100                                               # m km a year
    kwh = km * EVAN_KWH_KM                                              # m kWh a year
    lit_wk, km_wk, kwh_wk = lit / 365 * 7, km / 365 * 7, kwh / 365 * 7

    # electricity: real y-o-y change per quarter and band
    Q = {(y, q): v for y, q, *v in qep}
    mid = lambda y, q: dt.date(y, q * 3 - 1, 1)
    ly, lq = qep[-1][0], qep[-1][1]
    latest_ch = [Q[(ly, lq)][b] - Q[(ly - 1, lq)][b] * ratio(mid(ly, lq)) for b in range(4)]
    elec = {}
    for y, q in ((2025, 4), (2026, 1), (2026, 2), (2026, 3), (2026, 4)):
        r = ratio(mid(y, q))
        pub = (y, q) in Q
        ch = [Q[(y, q)][b] - Q[(y - 1, q)][b] * r if pub else latest_ch[b] for b in range(4)]
        pr = [Q[(y, q)][b] if pub else Q[(y - 1, q)][b] * r + latest_ch[b] for b in range(4)]
        elec[y * 10 + q] = {"pub": pub, "ch": ch, "pr": pr}
    pub_rise = (79 - 79 / 1.04) / 1.2

    pre_price = sum(P[START - dt.timedelta(days=7 * k)] for k in range(1, 5)) / 4
    last_pre = START - dt.timedelta(days=7)
    pre_cpi = cpi_at(dt.date(last_pre.year, last_pre.month, 1))
    pre_elec, pre_elec_cpi = elec[20254]["pr"][1], cpi_at(dt.date(2025, 11, 1))

    t = dict.fromkeys(["weeks", "lit", "dd", "prem_d", "de", "prem_e", "net", "netp", "nom", "e_vs", "e_sm",
                       "e_pub", "prem_dp", "e_est", "prem_d_nom"], 0.0)
    w = START
    while w <= end:
        m = dt.date(w.year, w.month, 1)
        c, rt = cpi_at(m), ratio(m)
        dd = P[w] - P[w - dt.timedelta(days=364)] * rt
        defl = cpi[ref] / c
        qk = w.year * 10 + (w.month - 1) // 3 + 1
        e = elec[qk]
        prem_d = lit_wk * dd / 100 * defl
        prem_e = kwh_wk * e["ch"][1] / 100 * defl
        prem_dp = lit_wk * (P[w] - pre_price * c / pre_cpi) / 100 * defl
        prem_ep = kwh_wk * (e["pr"][1] - pre_elec * c / pre_elec_cpi) / 100 * defl
        t["weeks"] += 1
        t["lit"] += lit_wk
        t["dd"] += dd
        t["de"] += e["ch"][1]
        t["prem_d"] += prem_d
        t["prem_e"] += prem_e
        t["net"] += prem_d - prem_e
        t["nom"] += (prem_d - prem_e) / defl
        t["prem_d_nom"] += prem_d / defl
        t["prem_dp"] += prem_dp
        t["netp"] += prem_dp - prem_ep
        t["e_vs"] += kwh_wk * e["ch"][0] / 100 * defl
        t["e_sm"] += kwh_wk * e["ch"][2] / 100 * defl
        t["e_pub"] += kwh_wk * pub_rise / 100 * defl
        t["e_est"] += 0 if e["pub"] else prem_e
        w += dt.timedelta(days=7)
    biz = vans["bus"] / (vans["bus"] + vans["priv"])

    def work_share(i):
        return sum(u[i] * u[i + 2] for u in VAN_USE if u[1]) / sum(u[i] * u[i + 2] for u in VAN_USE)

    w_priv, w_bus = work_share(2), work_share(3)
    work = (vans["bus"] * w_bus + vans["priv"] * w_priv) / (vans["bus"] + vans["priv"])
    out = {
        "w_priv": w_priv, "w_bus": w_bus, "work": work, "work_saving": t["net"] * work,
        "ktoe": ktoe, "l_per_ktoe": l_per_ktoe, "lit": lit, "l100": l100, "km": km, "kwh": kwh,
        "weeks": t["weeks"], "lit_win": t["lit"], "dd_avg": t["dd"] / t["weeks"], "de_avg": t["de"] / t["weeks"],
        "prem_d": t["prem_d"], "prem_e": t["prem_e"], "net": t["net"], "biz": biz, "headline": t["net"] * biz,
        "per_van": t["net"] / km_wk * vans["bus_avg"] * K1 * 7 / 365, "e_est": t["e_est"],
        "cpi_ref": cpi[ref], "pre_price": pre_price, "pub_rise": pub_rise,
        "km_share": km / (tr[2025] / 1e9 * K1 * 1000),
        "per_van_d": t["prem_d"] / km_wk * vans["bus_avg"] * K1 * 7 / 365,
        # diesel-only tests (2026-11-13: lead with the robust figures)
        "D1": t["prem_d"], "D2": t["prem_dp"], "D3": t["prem_d"] * (1 + DUKES_EXCESS),
        "D4": t["prem_d"] * dukes["gcv"] / dukes["ncv"], "D5": t["prem_d_nom"],
    }
    sens = {
        "S1": t["net"], "S2": t["netp"], "S3": t["prem_d"] * (1 + DUKES_EXCESS) - t["prem_e"],
        "S4": t["prem_d"] - t["e_vs"], "S5": t["prem_d"] - (0.5 * t["prem_e"] + 0.5 * t["e_pub"]),
        "S6": t["prem_d"] - t["e_pub"],
        "LOW": min(t["prem_d"], t["prem_dp"]) - 1.15 * t["e_pub"],
        "M1": t["prem_d"] * dukes["gcv"] / dukes["ncv"] - t["prem_e"], "M2": t["prem_d"] - t["e_sm"],
        "M3": t["prem_d"] - 1.15 * t["prem_e"], "M4": t["nom"],
    }
    out.update(sens)
    return out


# ================================================================ styling
INK, INK_2, MUTED, PANEL, RULE, ACCENT = "1A1A19", "52514E", "8A8983", "F4F4F1", "DCDCD6", "0B4F6C"
F_TITLE = Font(name="Calibri", size=18, bold=True, color=INK)
F_SUB = Font(name="Calibri", size=10, color=INK_2)
F_H1 = Font(name="Calibri", size=12, bold=True, color=ACCENT)
F_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_BODY = Font(name="Calibri", size=10, color=INK)
F_BOLD = Font(name="Calibri", size=10, bold=True, color=INK)
F_NOTE = Font(name="Calibri", size=9, italic=True, color=MUTED)
F_KPI = Font(name="Calibri", size=16, bold=True, color=ACCENT)
F_INPUT = Font(name="Calibri", size=10, bold=True, color="0000CC")
F_LINK = Font(name="Calibri", size=9, color="0563C1", underline="single")
F_SUBH = Font(name="Calibri", size=10, bold=True, italic=True, color=INK_2)
FILL_HDR = PatternFill("solid", fgColor=ACCENT)
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_DATA = PatternFill("solid", fgColor="EDEDED")
FILL_KEY = PatternFill("solid", fgColor="DDEBF7")
FILL_WARN = PatternFill("solid", fgColor="FCE4D6")
THIN = Side(style="thin", color=RULE)
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FMT_DATE, FMT_P, FMT_M, FMT_GBPM, FMT_PCT = "dd mmm yyyy", "0.00", "#,##0.0", "£#,##0.0\"m\"", "0.0%"

wb = Workbook()
wb.remove(wb.active)


def sheet(name, widths, tab=None):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90
    if tab:
        ws.sheet_properties.tabColor = tab
    for i, w in enumerate(widths):
        ws.column_dimensions[L(i + 1)].width = w
    return ws


def put(ws, ref, value, font=F_BODY, fmt=None, fill=None, wrap=False, border=False, align=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, vertical="top" if wrap else "center", horizontal=align)
    return c


def head(ws, row, labels, col0=2, height=30):
    for i, lab in enumerate(labels):
        c = ws.cell(row, col0 + i, lab)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = height


def title(ws, t, sub):
    put(ws, "B2", t, F_TITLE)
    put(ws, "B3", sub, F_SUB)


def step_writer(ws, name, refs, row0):
    """Rows of the form: ID | what | value | unit | where it comes from / how | link. Inputs (yellow = assumption,
    grey = source) and sums (white; blue = a result to quote). refs[id] = absolute address of the value."""
    state = {"r": row0}

    def section(lab):
        put(ws, f"B{state['r'] + 1}", lab, F_H1)
        state["r"] += 2

    def sub(lab):
        put(ws, f"C{state['r']}", lab, F_SUBH)
        state["r"] += 1

    def inp(iid, lab, val, unit, assume, text, link="", fmt=None):
        r = state["r"]
        put(ws, f"B{r}", iid, F_BOLD)
        put(ws, f"C{r}", lab, wrap=True)
        put(ws, f"D{r}", val, F_INPUT if assume else F_BODY, fmt, FILL_INPUT if assume else FILL_DATA, border=True)
        put(ws, f"E{r}", unit, F_NOTE)
        put(ws, f"F{r}", text, F_NOTE, wrap=True)
        if link:
            put(ws, f"G{r}", "link", F_LINK).hyperlink = link
        ws.row_dimensions[r].height = 15 * (1 + len(text) // 100)
        refs[iid] = f"{name}!$D${r}"
        state["r"] += 1
        return refs[iid]

    def calc(cid, lab, fml, unit, how, fmt, key=False):
        assert not how.startswith("="), "a note starting with '=' becomes a formula (#NAME?)"
        r = state["r"]
        refs[cid] = f"{name}!$D${r}"
        put(ws, f"B{r}", cid, F_BOLD)
        put(ws, f"C{r}", lab, F_BOLD if key else F_BODY, wrap=True)
        put(ws, f"D{r}", fml, F_BOLD if key else F_BODY, fmt, FILL_KEY if key else None, border=True)
        put(ws, f"E{r}", unit, F_NOTE)
        put(ws, f"F{r}", how, F_NOTE, wrap=True)
        ws.row_dimensions[r].height = 15 * (1 + len(how) // 100)
        state["r"] += 1
        return refs[cid]

    return section, sub, inp, calc, state


U_SUB = ("https://www.gov.uk/government/statistics/uk-road-transport-fuel-consumption-at-regional-and-local-"
         "authority-level-2005-to-2024")
U_METH = ("https://assets.publishing.service.gov.uk/media/6a3ba0f5eaee00074150f312/subnational-road-transport-"
          "fuel-consumption-2024-methodology-report.pdf")
U_DUKES = "https://www.gov.uk/government/statistics/dukes-calorific-values"
U_TRA = "https://roadtraffic.dft.gov.uk/downloads"
U_GHG = "https://www.gov.uk/government/collections/government-conversion-factors-for-company-reporting"
U_ZAP = "https://www.zapmap.com/ev-stats/charging-price-index"
U_VAN = "https://www.gov.uk/government/statistics/van-statistics-2019-to-2020"
U_PR = "https://www.gov.uk/government/statistics/weekly-road-fuel-prices"
U_QEP = "https://www.gov.uk/government/statistical-data-sets/gas-and-electricity-prices-in-the-non-domestic-sector"
U_CPI = "https://www.ons.gov.uk/economy/inflationandpriceindices/timeseries/d7bt/mm23"


# ================================================================ build
def build():
    prices = load_prices()
    cpi = load_cpi()
    boroughs, desnz_lon_2024, dukes, tr, qep, vans = load_old()
    verify_raw(boroughs, qep)
    latest_week = prices[-1][0]
    ref_month = max(cpi)
    end = END_DEFAULT if latest_week > END_DEFAULT else latest_week

    s_step = sheet("Step_by_step", [2, 5, 52, 14, 10, 80], ACCENT)
    s_read = sheet("Read_me", [2, 110], ACCENT)
    s_calc = sheet(SHEET, [2, 6, 58, 14, 13, 82, 8], "4A3AA7")
    s_sens = sheet("Sensitivity", [2, 6, 64, 16, 11, 62, 44, 8], ACCENT)
    s_wk = sheet("Weekly", [12] + [11] * 31, "4A3AA7")
    s_ck = sheet("Checks", [2, 58, 16, 16, 12, 8], "70AD47")
    s_src = sheet("Sources", [2, 4, 62, 60, 16, 70, 44], "8A8983")
    s_dd = sheet("Data_Diesel", [13, 11, 9, 7, 12], "8A8983")
    s_dc = sheet("Data_CPI", [12, 10], "8A8983")
    s_de = sheet("Data_Elec", [8, 8, 9, 12, 12, 12, 12], "8A8983")
    s_db = sheet("Data_Boroughs", [12, 14, 28, 12], "8A8983")
    s_vu = sheet("Data_VanUse", [2, 52, 10, 14, 14, 14, 14], "8A8983")

    # ------------------------------------------------------------ Data tabs
    title(s_dd, "DESNZ weekly road fuel prices: diesel (ULSD)", "UK average pump price each Monday. Ex-VAT = pump / (1 + VAT). "
          f"File: {os.path.basename(F_PRICES)}")
    head(s_dd, 5, ["Week (Monday)", "Pump p/L", "Duty p/L", "VAT %", "Ex-VAT p/L"], col0=1)
    for i, (d, pump, duty, vat) in enumerate(prices):
        r = 6 + i
        s_dd.cell(r, 1, d).number_format = FMT_DATE
        s_dd.cell(r, 2, pump).fill = FILL_DATA
        s_dd.cell(r, 3, duty).fill = FILL_DATA
        s_dd.cell(r, 4, vat).fill = FILL_DATA
        s_dd.cell(r, 5, f"=B{r}/(1+D{r}/100)").number_format = FMT_P
    dd_last = 5 + len(prices)
    DD_D, DD_P = f"Data_Diesel!$A$6:$A${dd_last}", f"Data_Diesel!$E$6:$E${dd_last}"

    title(s_dc, "ONS CPI, all items (D7BT, 2015 = 100)", f"Monthly. File: {os.path.basename(F_CPI)}")
    head(s_dc, 5, ["Month", "CPI"], col0=1)
    for i, (m, v) in enumerate(sorted(cpi.items())):
        s_dc.cell(6 + i, 1, m).number_format = "mmm yyyy"
        s_dc.cell(6 + i, 2, v).fill = FILL_DATA
    dc_last = 5 + len(cpi)
    CPI_M, CPI_V = f"Data_CPI!$A$6:$A${dc_last}", f"Data_CPI!$B$6:$B${dc_last}"

    title(s_de, "DESNZ QEP Table 3.4.2: non-domestic electricity, p/kWh incl. CCL, excl. VAT",
          "Size bands by electricity bought a year: Very Small 0-20 MWh, Small 20-499, Small/Medium 500-1,999, Medium 2,000-19,999.")
    head(s_de, 5, ["Year", "Quarter", "Key", *BANDS], col0=1)
    for i, (y, q, *v) in enumerate(qep):
        r = 6 + i
        s_de.cell(r, 1, y)
        s_de.cell(r, 2, q)
        s_de.cell(r, 3, f"=A{r}*10+B{r}")
        for j, x in enumerate(v):
            c = s_de.cell(r, 4 + j, x)
            c.number_format, c.fill = FMT_P, FILL_DATA
    de_last = 5 + len(qep)
    DE_K = f"Data_Elec!$C$6:$C${de_last}"
    DE_B = {b: f"Data_Elec!${L(4 + j)}$6:${L(4 + j)}${de_last}" for j, b in enumerate(BANDS)}

    title(s_db, "DESNZ sub-national road fuel 2024: diesel LGVs, London's 33 boroughs (ktoe)",
          "Sheet '2024', column 'Diesel LGV total'. Gross CV basis, includes the biodiesel blend.")
    head(s_db, 5, ["LA code", "Area", "Borough", "2024 ktoe"], col0=1)
    for i, (code, area, name, v) in enumerate(boroughs):
        for j, x in enumerate((code, area, name, v)):
            c = s_db.cell(6 + i, 1 + j, x)
        c.number_format, c.fill = "0.000", FILL_DATA
    db_tot = 6 + len(boroughs)
    put(s_db, f"C{db_tot}", "London: sum of the 33 boroughs", F_BOLD)
    put(s_db, f"D{db_tot}", f"=SUM(D6:D{db_tot - 1})", F_BOLD, "0.000")
    put(s_db, f"C{db_tot + 1}", "DESNZ's own Inner + Outer London totals", F_NOTE)
    put(s_db, f"D{db_tot + 1}", desnz_lon_2024, F_NOTE, "0.000")

    title(s_vu, "DfT Van Survey 2019-20: what vans are mainly used for",
          "Shares of LONDON vans by main use (VAN0404) and average miles a year by main use for GREAT BRITAIN (VAN0211; "
          "no London table exists). Used to find how much London van driving is work driving, including vans kept by "
          "individuals. Sole traders count as business-kept in this survey.")
    head(s_vu, 5, ["Main use", "Work?", "London privately kept: share of vans", "London business-kept: share of vans",
                   "GB privately kept: average miles", "GB business-kept: average miles"], height=56)
    for i, (use, wk, lp, lb, mp, mb) in enumerate(VAN_USE):
        r = 6 + i
        put(s_vu, f"B{r}", use)
        put(s_vu, f"C{r}", "Yes" if wk else "No", align="center")
        for col, v, fmt in (("D", lp, "0.0%"), ("E", lb, "0.0%"), ("F", mp, "#,##0"), ("G", mb, "#,##0")):
            put(s_vu, f"{col}{r}", v, fmt=fmt, fill=FILL_DATA)
    vu_last = 5 + len(VAN_USE)
    put(s_vu, f"B{vu_last + 2}", "Share of miles that are work driving (share x miles, work uses / all uses)", F_BOLD)
    for col, mcol in (("D", "F"), ("E", "G")):
        rng = lambda c: f"{c}6:{c}{vu_last}"
        put(s_vu, f"{col}{vu_last + 2}", f'=SUMPRODUCT(({rng("C")}="Yes")*{rng(col)}*{rng(mcol)})/'
            f'SUMPRODUCT({rng(col)}*{rng(mcol)})', F_BOLD, FMT_PCT)
    VU_PRIV, VU_BUS = f"Data_VanUse!$D${vu_last + 2}", f"Data_VanUse!$E${vu_last + 2}"
    put(s_vu, f"B{vu_last + 4}", "Notes: 31% of survey respondents gave no single main use; DfT assumes they are like the "
        "rest. Region = keeper's postcode, not where the van is driven. Mixing London shares with GB mileage is a T&E "
        "estimate.", F_NOTE)

    # ------------------------------------------------------------ Step_by_step (main path only)
    ws = s_calc
    title(ws, "Workings: every input and sum behind the Step_by_step tab",
          "Five steps. Each lists its inputs first, then the sums that use them. Yellow = an assumption you can change. "
          "Grey = a figure from a source (link on the right). White = worked out. Blue = a result to quote. "
          "Inputs used only by the what-if tests are on the Sensitivity tab.")
    head(ws, 5, ["ID", "What", "Value", "Unit", "Where it comes from / how it is worked out", "Link"])
    I = {}
    section, sub, inp, calc, st = step_writer(ws, SHEET, I, 6)
    C = I     # one namespace: inputs and sums share it

    section("The period")
    inp("W1", "First week of the oil shock (a Monday)", START, "date", True,
        "T&E choice: the first DESNZ price week after the US/Israeli strikes on Iran.", fmt=FMT_DATE)
    inp("W2", "Last week counted (a Monday)", end, "date", True,
        f"T&E choice: w/c {end:%d %b} = to {end + dt.timedelta(days=6):%d %b %Y}. Any Monday up to DESNZ's latest "
        f"(w/c {latest_week:%d %b %Y}) works.", fmt=FMT_DATE)

    section("Step 1. How much diesel do London's vans use in a year?")
    sub("What goes in")
    inp("V1", "Diesel used by vans in London, 2024 (latest year)", f"=Data_Boroughs!D{db_tot}", "ktoe", False,
        "DESNZ, Sub-national road transport fuel consumption 2005-2024: sheet 2024, 'Diesel LGV total', added up over the "
        "33 boroughs (Data_Boroughs tab). Used for 2026 as it stands: since 2024 van traffic grew ~2% and more vans went "
        "electric, which almost cancel (+0.3%). ktoe = thousand tonnes of oil equivalent, an energy unit.", U_SUB, "0.0")
    inp("V2", "Litres of diesel in 1 ktoe", f"={TOE_GJ}/{dukes['gcv']}*{dukes['lpt']}/1000", "m litres", False,
        f"DESNZ, DUKES Annex A: 1 toe = {TOE_GJ} GJ; 1 tonne of diesel = {dukes['gcv']:.2f} GJ (A.1, gross, 'White "
        f"diesel' 2025) and {dukes['lpt']:,.0f} litres (A.3). So {TOE_GJ} / {dukes['gcv']:.2f} x {dukes['lpt']:,.0f} "
        f"/ 1,000.", U_DUKES, "0.0000")
    inp("V3", "How far DESNZ's local estimates run above diesel actually sold", DUKES_EXCESS, "%", False,
        "DESNZ sub-national methodology note 2024, page 5: nationally the local model comes out 6.9% above fuel sales "
        "(DUKES), so we scale it down.", U_METH, FMT_PCT)
    sub("The sum")
    calc("C1", "Diesel London's vans use a year", f"={I['V1']}*{I['V2']}/(1+{I['V3']})", "m litres a year",
         "V1 x V2 / (1 + V3).", FMT_M, key=True)
    calc("C2", "Diesel used per week", f"={C['C1']}/365*7", "m litres a week", "C1 / 365 x 7 (spread evenly through "
         "the year).", "0.000")

    section("Step 2. How far is that, and how much electricity would electric vans need for it?")
    sub("What goes in")
    inp("E1", "Average diesel van fuel use", f"={GHG_VAN[0]}/{GHG_VAN[1]}*100", "L per 100km", False,
        f"DESNZ greenhouse gas conversion factors 2026, diesel van average: {GHG_VAN[0]} kg CO2e per km / "
        f"{GHG_VAN[1]} kg CO2e per litre x 100.", U_GHG, "0.00")
    inp("E2", "Electricity an electric van uses", EVAN_KWH_KM, "kWh per km", False,
        "DESNZ greenhouse gas conversion factors 2026: battery-electric van, average (up to 3.5t).", U_GHG, "0.000")
    sub("The sum")
    calc("C3", "Kilometres London's diesel vans drive a year", f"={C['C1']}/{I['E1']}*100", "m km a year",
         "C1 / E1 x 100. Cross-check: about 90% of all London van km in DfT's traffic count (Sensitivity tab).",
         "#,##0")
    calc("C4", "Electricity to drive the same km", f"={C['C3']}*{I['E2']}", "m kWh a year", "C3 x E2.", "#,##0")
    calc("C5", "Electricity per week", f"={C['C4']}/365*7", "m kWh a week", "C4 / 365 x 7.", "0.00")

    section("Step 3. How much did prices change? (worked out week by week on the Weekly tab)")
    sub("What goes in")
    inp("P1", "Diesel pump prices: latest week in the data", f"=MAX({DD_D})", "date", False,
        "DESNZ weekly road fuel prices, UK average diesel each Monday (Data_Diesel tab). VAT is taken off (businesses "
        "reclaim it); fuel duty stays in.", U_PR, FMT_DATE)
    inp("P2", "Inflation (CPI): latest month in the data", f"=INDEX({CPI_M},COUNT({CPI_V}))", "month", False,
        "ONS consumer prices index D7BT (Data_CPI tab). Last year's prices are raised by inflation, so only the real "
        "rise counts. All £ are in this month's money; later months are held at its level.", U_CPI, "mmm yyyy")
    inp("P3", "Business electricity prices: latest quarter in the data", f"=MAX({DE_K})", "yyyyq", False,
        "DESNZ quarterly energy prices, Table 3.4.2: non-domestic electricity incl. Climate Change Levy, excl. VAT "
        "(Data_Elec tab). Jul-Dec 2026 not published yet (due 17 Dec 2026): the Apr-Jun change is carried forward.",
        U_QEP, "0")
    inp("P4", "Electricity tariff size band", "Small", "band", True,
        "T&E assumption. Small = 20-499 MWh a year: a depot charging a handful to a few dozen vans. Other bands and "
        "public charging are tested on the Sensitivity tab.")
    sub("The sum")
    calc("C6", "Inflation index, latest month (P2)", f"=INDEX({CPI_V},COUNT({CPI_V}))", "index",
         "Used to put every week's £ into P2's prices.", "0.0")
    calc("C7", "Inflation over the latest 12 months", f"={C['C6']}/INDEX({CPI_V},COUNT({CPI_V})-12)", "ratio",
         "Used for months ONS hasn't published yet.", "0.0000")

    WK0 = 21                                   # first weekly row on the Weekly tab (Part A electricity sits above)
    n_wk = 0
    d = dt.date(2026, 1, 5)
    while d <= latest_week:
        n_wk += 1
        d += dt.timedelta(days=7)
    wk_last = WK0 + n_wk - 1
    WC = lambda col: f"Weekly!${col}${WK0}:${col}${wk_last}"
    WIN = WC("B")
    S = lambda col: f"SUMIFS({WC(col)},{WIN},1)"

    section("Step 4. Add up every week from W1 to W2 (one row per week on the Weekly tab)")
    sub("The sum")
    calc("C8", "Weeks counted", f"=COUNTIF({WIN},1)", "weeks", "W1 to W2.", "0")
    calc("C9", "Diesel London's vans bought in those weeks", f"={S('N')}", "m litres", "C2 x weeks.", FMT_M)
    calc("C10", "Average rise in the diesel price vs the same week a year earlier", f"=AVERAGEIFS({WC('L')},{WIN},1)",
         "p per litre", "Excl. VAT, after inflation.", "0.0")
    calc("C11", "Extra spent on diesel, all London vans", f"={S('O')}", "£m",
         "Each week: litres x price rise. Added up.", FMT_GBPM, key=True)
    calc("C12", "Average change in business electricity price vs a year earlier", f"=AVERAGEIFS({WC('Q')},{WIN},1)",
         "p per kWh", "After inflation. Negative = cheaper.", FMT_P)
    calc("C13", "Extra spent on electricity if those vans had been electric", f"={S('S')}", "£m",
         "Each week: kWh x price change. Added up. Negative = they'd have paid less.", FMT_GBPM)
    calc("C14", "Avoided by going electric, all London vans", f"={C['C11']}-{C['C13']}", "£m", "C11 - C13.",
         FMT_GBPM, key=True)
    calc("C15", "of which rests on the estimated Jul-Dec electricity price",
         f"=SUMIFS({WC('S')},{WIN},1,{WC('U')},TRUE)", "£m", "Part of C13.", FMT_GBPM)

    section("Step 5. How much of that is London's businesses?")
    sub("What goes in")
    inp("B1", "Miles a year driven by business-kept vans in London", vans["bus"], "bn miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, business-kept: vans kept by a company, partnership or sole "
        "trader (report p5).", U_VAN, "0.000")
    inp("B2", "Miles a year driven by privately kept vans in London", vans["priv"], "bn miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, privately kept (by individuals). 'Unknown' keepership is left "
        "out, as DfT does.", U_VAN, "0.000")
    inp("B3", "Miles a year by an average London business van", vans["bus_avg"], "miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, business-kept average.", U_VAN, "#,##0")
    sub("The sum")
    calc("C16", "Business share of London van miles", f"={I['B1']}/({I['B1']}+{I['B2']})", "%", "B1 / (B1 + B2).",
         FMT_PCT)
    calc("C17", "Extra spent on diesel, business-kept vans", f"={C['C11']}*{C['C16']}", "£m", "C11 x C16.", FMT_GBPM)
    calc("C18", "HEADLINE: avoided by London's businesses had their vans been electric", f"={C['C14']}*{C['C16']}", "£m",
         "C14 x C16.", FMT_GBPM, key=True)
    calc("C19", "Per business van", f"={C['C14']}/({C['C3']}/365*7)*{I['B3']}*{K1}*7/365", "£ per van",
         "Saving per km (C14 / the diesel km driven per week x weeks) x the km an average business van drives in the "
         "same weeks (B3 x 1.609 km a mile).", "£#,##0", key=True)
    calc("C20", "Per day, business-kept vans", f"={C['C18']}/({C['C8']}*7)", "£m a day", "C18 / days.", "£0.00\"m\"")
    calc("C21", "Range, changing one assumption at a time", "=Sensitivity!F20", "£m", "Sensitivity tab.", None, key=True)
    calc("C22", "Low case, all the cautious assumptions together", "=Sensitivity!F13", "£m", "Sensitivity tab.",
         FMT_GBPM)
    sub("Wider definition: every van mainly used for work, including vans kept by individuals (an alternative, not "
        "added on)")
    inp("B4", "Privately kept London vans: share of their miles that are work driving", f"={VU_PRIV}", "%", False,
        "DfT Van Survey 2019-20: London shares by main use (VAN0404) x GB average miles by main use (VAN0211), "
        "Data_VanUse tab. Vans kept by individuals but mainly used for work (sole traders are already in B1). T&E "
        "estimate (London x GB mix).", U_VAN, FMT_PCT)
    inp("B5", "Business-kept London vans: share of their miles that are work driving", f"={VU_BUS}", "%", False,
        "DfT Van Survey 2019-20: same tables, Data_VanUse tab.", U_VAN, FMT_PCT)
    calc("C23", "Work driving as a share of all London van miles", f"=({I['B1']}*{I['B5']}+{I['B2']}*{I['B4']})/"
         f"({I['B1']}+{I['B2']})", "%", "(B1 x B5 + B2 x B4) / (B1 + B2).", FMT_PCT)
    calc("C24", "Avoided by every van mainly used for work", f"={C['C14']}*{C['C23']}", "£m",
         "C14 x C23. An alternative to the C18 headline, not added to it.", FMT_GBPM, key=True)
    sub("Diesel cost per van (added 13 Nov 2026)")
    calc("C25", "Extra spent on diesel per business van", f"={C['C11']}/({C['C3']}/365*7)*{I['B3']}*{K1}*7/365",
         "£ per van", "Extra diesel per km (C11 / the diesel km driven per week x weeks) x the km an average business "
         "van drives in the same weeks (B3 x 1.609 km a mile).", "£#,##0", key=True)

    dv = DataValidation(type="list", formula1='"' + ",".join(BANDS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(I["P4"].split("!")[1].replace("$", ""))
    ws.freeze_panes = "D6"

    # ------------------------------------------------------------ Sensitivity: tests + the inputs only they use
    sw = s_sens
    title(sw, "Sensitivity: how much does the answer move?",
          "Each test changes ONE assumption from the central case, except the low case. £m, in the P2 month's prices. "
          "The inputs only these tests use are at the bottom of this tab.")
    X = {}
    xsec, xsub, xinp, xcalc, xst = step_writer(sw, "Sensitivity", X, 24)
    xsec("Inputs used only by the tests above")
    xsub("Pre-shock baseline (test S2)")
    xinp("X1", "Weeks before the shock to average", 4, "weeks", True,
         "T&E choice. The headline compares with the same week a year earlier instead.", fmt="0")
    xcalc("X2", "Diesel price just before the shock, excl. VAT",
          f"=AVERAGEIFS({DD_P},{DD_D},\">=\"&({I['W1']}-7*{X['X1']}),{DD_D},\"<\"&{I['W1']})", "p per litre",
          "Average of the X1 weeks before W1 (Data_Diesel tab).", FMT_P)
    xcalc("X3", "Inflation index in the month of those weeks",
          f"=IFERROR(INDEX({CPI_V},MATCH(DATE(YEAR({I['W1']}-7),MONTH({I['W1']}-7),1),{CPI_M},0)),{C['C6']})", "index",
          "February 2026 for a 2 March start.", "0.0")
    qk = f"(YEAR({I['W1']})*10+ROUNDUP(MONTH({I['W1']})/3,0))"
    xcalc("X4", "Quarter before the shock", f"=IF(MOD({qk},10)=1,{qk}-7,{qk}-1)", "yyyyq", "20254 = Oct-Dec 2025.", "0")
    # Weekly Part A: rows 7-11 = quarters, C = key, D = published?, S = price and T = real change (selected band)
    ELK, ELP, ELC = "Weekly!$C$8:$C$12", "Weekly!$S$8:$S$12", "Weekly!$T$8:$T$12"
    xcalc("X5", "Electricity price in that quarter, chosen band", f"=INDEX({ELP},MATCH({X['X4']},{ELK},0))",
          "p per kWh", "Weekly tab, Part A.", FMT_P)
    xcalc("X6", "Inflation index, middle month of that quarter",
          f"=IFERROR(INDEX({CPI_V},MATCH(DATE(INT({X['X4']}/10),MOD({X['X4']},10)*3-1,1),{CPI_M},0)),{C['C6']})",
          "index", "November 2025 for the Oct-Dec 2025 quarter.", "0.0")
    xsub("Public rapid charging (tests S5, S6 and the low case)")
    xinp("X7", "Public rapid charging price, Sep 2026 (incl. VAT)", 79, "p per kWh", False,
         "Zapmap Charging Price Index: 50kW+ pay as you go, Sep 2026.", U_ZAP, "0")
    xinp("X8", "Public rapid charging price rise vs a year earlier", 0.04, "%", False,
         "Zapmap Charging Price Index: 'up about 4% since Sep 2025'. A spot reading, not a full series.", U_ZAP, FMT_PCT)
    xcalc("X9", "Public rapid charging: price rise, excl. VAT", f"=({X['X7']}-{X['X7']}/(1+{X['X8']}))/1.2",
          "p per kWh", "(X7 - X7 / (1 + X8)) / 1.2 (VAT at 20%).", FMT_P)
    xsub("Net calorific value (test M1)")
    xinp("X10", "Energy in one tonne of diesel, 'gross' value (as in V2)", dukes["gcv"], "GJ", False,
         "DESNZ, DUKES Annex A.1: row 'White diesel', 2025.", U_DUKES, "0.000")
    xinp("X11", "Energy in one tonne of diesel, 'net' value", dukes["ncv"], "GJ", False,
         "DESNZ, DUKES Annex A.2: row 'White diesel', 2025.", U_DUKES, "0.000")
    xsub("Cross-check on Step 2 (not a test)")
    xinp("X12", "Van traffic in London, 2025", tr[2025] / 1e9, "bn miles", False,
         "DfT road traffic statistics: London, light goods vehicles, 2025.", U_TRA, "0.000")
    xcalc("X13", "Step 2's diesel km as a share of all London van km", f"={C['C3']}/({X['X12']}*{K1}*1000)", "%",
          "C3 / (X12 x 1.609 x 1,000). About 92% of vans on the road are diesel (DfT VEH1103), so ~90% fits.", FMT_PCT)

    head(sw, 6, ["#", "Main tests", "All London vans", "vs central", "Business-kept vans", "What changes"])
    c11, c13 = C["C11"], C["C13"]
    main = [
        ("S1", "Central", f"={C['C14']}", "Year on year, DESNZ volumes scaled to DUKES, Small depot tariff."),
        ("S2", "Rise since just before the shock", f"={S('AB')}",
         "Diesel vs the X1 weeks before W1; electricity vs the quarter before."),
        ("S3", "Diesel volume as DESNZ publishes it", f"={c11}*(1+{I['V3']})-{c13}", "No scaling to fuel sales (+6.9%)."),
        ("S4", "Smallest business tariff (Very Small band)", f"={c11}-{S('AD')}", "0-20 MWh a year."),
        ("S5", "Half the charging at public rapid chargers", f"={c11}-(0.5*{c13}+0.5*{S('AF')})", "Zapmap prices (X7-X9)."),
        ("S6", "All charging at public rapid chargers", f"={c11}-{S('AF')}", "Zapmap prices (X7-X9)."),
        ("LOW", "Low case: all the cautious ones together", f"=MIN({c11},{S('X')})-1.15*{S('AF')}",
         "Lower of the two baselines, all public charging, electric vans use 15% more."),
    ]
    minor = [
        ("M1", "Net instead of gross calorific value", f"={c11}*{X['X10']}/{X['X11']}-{c13}", "X10 / X11."),
        ("M2", "Larger business tariff (Small/Medium band)", f"={c11}-{S('AE')}", "500-1,999 MWh a year."),
        ("M3", "Electric vans use 15% more electricity", f"={c11}-1.15*{c13}", "Charging losses, cold, stop-start."),
        ("M4", "Money of the day (not uprated to P2's prices)", f"={S('AC')}", ""),
    ]
    SENS = {}

    def sens_row(r, sid, lab, fml, what, bold=False):
        SENS[sid] = r
        put(sw, f"B{r}", sid, F_BOLD)
        put(sw, f"C{r}", lab, F_BOLD if bold else F_BODY)
        put(sw, f"D{r}", fml, fmt=FMT_GBPM, border=True)
        put(sw, f"E{r}", f"=D{r}/$D$7-1", fmt="+0%;-0%;0%", border=True)
        put(sw, f"F{r}", f"=D{r}*{C['C16']}", F_BOLD, FMT_GBPM, FILL_KEY if bold else None, border=True)
        put(sw, f"G{r}", what, F_NOTE)

    for i, (sid, lab, fml, what) in enumerate(main):
        sens_row(7 + i, sid, lab, fml, what, bold=sid in ("S1", "LOW"))
    assert SENS["LOW"] == 13
    head(sw, 15, ["#", "Smaller tests", "All London vans", "vs central", "Business-kept vans", "What changes"])
    for i, (sid, lab, fml, what) in enumerate(minor):
        sens_row(16 + i, sid, lab, fml, what)
    put(sw, "C20", "Range, one assumption at a time (S1-S6 and M1-M4)", F_BOLD)
    one_at_a_time = "D7:D12,D16:D19"
    for c in "DF":
        rng = one_at_a_time.replace("D", c)
        put(sw, f"{c}20", f'=TEXT(MIN({rng}),"£#,##0")&"m to "&TEXT(MAX({rng}),"£#,##0")&"m"', F_BOLD,
            border=True, align="right")
    put(sw, "C22", "Public charging matters most: a van charged on the street pays far more per kWh, though in 2026 those "
        "prices rose only ~4%. S2-S6 and M1-M4 keep every other setting at the central case.", F_NOTE, wrap=True)
    sw.merge_cells("C22:G22")
    sw.row_dimensions[22].height = 28

    # diesel cost on its own (2026-11-13, user: "the figures that are robust ... how much diesel drivers have been
    # affected"): it rests on measured pump prices, so only the volume, baseline and inflation choices can move it
    d0 = xst["r"] + 2
    put(sw, f"B{d0}", "Diesel cost to London's vans on its own: how much does it move?", F_H1)
    head(sw, d0 + 1, ["#", "Diesel tests (no electric comparison)", "All London vans", "vs central", "Business-kept vans",
                      "What changes"])
    dtests = [
        ("D1", "Central", f"={c11}", "Year on year, real terms, DESNZ volume scaled to fuel sales."),
        ("D2", "Rise since just before the shock", f"={S('X')}", "Diesel vs the X1 weeks before W1."),
        ("D3", "Diesel volume as DESNZ publishes it", f"={c11}*(1+{I['V3']})", "No scaling to fuel sales (+6.9%)."),
        ("D4", "Net instead of gross calorific value", f"={c11}*{X['X10']}/{X['X11']}", "X10 / X11."),
        ("D5", "Money of the day (not uprated to P2's prices)", f"={S('AG')}", ""),
    ]
    DS = {}
    for i, (sid, lab, fml, what) in enumerate(dtests):
        r = d0 + 2 + i
        DS[sid] = r
        put(sw, f"B{r}", sid, F_BOLD)
        put(sw, f"C{r}", lab, F_BOLD if sid == "D1" else F_BODY)
        put(sw, f"D{r}", fml, fmt=FMT_GBPM, border=True)
        put(sw, f"E{r}", f"=D{r}/$D${d0 + 2}-1", fmt="+0%;-0%;0%", border=True)
        put(sw, f"F{r}", f"=D{r}*{C['C16']}", F_BOLD, FMT_GBPM, FILL_KEY if sid == "D1" else None, border=True)
        put(sw, f"G{r}", what, F_NOTE)
    d_rng = d0 + 2 + len(dtests)
    put(sw, f"C{d_rng}", "Range across the diesel tests", F_BOLD)
    for c in "DF":
        put(sw, f"{c}{d_rng}", f'=TEXT(MIN({c}{d0 + 2}:{c}{d_rng - 1}),"£#,##0")&"m to "&'
            f'TEXT(MAX({c}{d0 + 2}:{c}{d_rng - 1}),"£#,##0")&"m"', F_BOLD, border=True, align="right")
    put(sw, f"C{d_rng + 1}", "Every test is at or above the central figure except D5 (prices of the day), so 'about "
        "£Xm' is cautious. The weekly pump prices themselves are measured, not estimated.", F_NOTE)
    D_RNG_ALL, D_RNG_BIZ = f"Sensitivity!D{d_rng}", f"Sensitivity!F{d_rng}"

    # ------------------------------------------------------------ Weekly: Part A electricity per quarter, Part B weeks
    put(s_wk, "A2", "Workings: electricity by quarter, then diesel and electricity week by week", F_TITLE)
    put(s_wk, "A3", "£m are in the P2 month's prices (Workings) unless the column says otherwise.", F_SUB)
    put(s_wk, "A5", "Part A. Business electricity: real price change each quarter (DESNZ QEP 3.4.2, depot tariff)", F_H1)
    labs = ["Quarter", "Key", "Published?", "CPI month (mid-quarter)", "CPI ratio y-o-y"]
    for _b in BANDS:
        labs += ["Price, p/kWh", "Same qtr a year earlier", "Real change, p/kWh"]
    labs += ["Price, p/kWh", "Real change, p/kWh"]
    head(s_wk, 7, labs, col0=2, height=44)
    for j, b in enumerate(BANDS):
        put(s_wk, f"{L(7 + 3 * j)}6", b, F_BOLD)
    put(s_wk, "S6", "Chosen band (Workings P4)", F_BOLD)
    for i, (y, q) in enumerate([(2025, 4), (2026, 1), (2026, 2), (2026, 3), (2026, 4)]):
        r = 8 + i
        put(s_wk, f"B{r}", f"{y} Q{q}")
        put(s_wk, f"C{r}", y * 10 + q, fmt="0")
        put(s_wk, f"D{r}", f"=ISNUMBER(MATCH(C{r},{DE_K},0))")
        put(s_wk, f"E{r}", f"=DATE(INT(C{r}/10),MOD(C{r},10)*3-1,1)", fmt="mmm yyyy")
        put(s_wk, f"F{r}", f"=IFERROR(INDEX({CPI_V},MATCH(E{r},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(E{r},-12),{CPI_M},0)),"
            f"{C['C7']})", fmt="0.0000")
        for j, b in enumerate(BANDS):
            cp, cb, cc = L(7 + 3 * j), L(8 + 3 * j), L(9 + 3 * j)
            put(s_wk, f"{cb}{r}", f"=INDEX({DE_B[b]},MATCH(C{r}-10,{DE_K},0))", fmt=FMT_P)
            put(s_wk, f"{cp}{r}", f"=IF(D{r},INDEX({DE_B[b]},MATCH(C{r},{DE_K},0)),{cb}{r}*F{r}+{cc}$15)", fmt=FMT_P)
            put(s_wk, f"{cc}{r}", f"=IF(D{r},{cp}{r}-{cb}{r}*F{r},{cc}$15)", F_BOLD, FMT_P)
        put(s_wk, f"S{r}", f"=INDEX($G{r}:$R{r},MATCH({I['P4']},$G$6:$R$6,0))", fmt=FMT_P)
        put(s_wk, f"T{r}", f"=INDEX($G{r}:$R{r},MATCH({I['P4']},$G$6:$R$6,0)+2)", F_BOLD, FMT_P)
    put(s_wk, "B14", "Latest published quarter", F_BOLD)
    put(s_wk, "C14", f"=MAX({DE_K})", F_BOLD, "0")
    put(s_wk, "B15", "Its real change (used for unpublished quarters)", F_BOLD)
    for j in range(4):
        cc = L(9 + 3 * j)
        put(s_wk, f"{cc}15", f"=INDEX({DE_B[BANDS[j]]},MATCH($C$14,{DE_K},0))-INDEX({DE_B[BANDS[j]]},MATCH($C$14-10,{DE_K},0))*"
            f"IFERROR(INDEX({CPI_V},MATCH(DATE(INT($C$14/10),MOD($C$14,10)*3-1,1),{CPI_M},0))/INDEX({CPI_V},"
            f"MATCH(EDATE(DATE(INT($C$14/10),MOD($C$14,10)*3-1,1),-12),{CPI_M},0)),{C['C7']})", F_BOLD, FMT_P)
    s_wk.conditional_formatting.add("B8:T12", FormulaRule(formula=["$D8=FALSE"], fill=FILL_WARN))
    put(s_wk, "B16", "Real change = price - the same quarter a year earlier x CPI ratio. Shaded = not yet published by "
        "DESNZ (next QEP 17 Dec 2026): ESTIMATE, the latest published real change carried forward.", F_NOTE)

    put(s_wk, "A18", "Part B. Week by week. Column B = 1 inside the window (W1 to W2); Workings step 4 adds those rows.",
        F_H1)
    put(s_wk, "V18", "Only for the Sensitivity tab", F_H1)
    cols = [
        ("A", "Week (Monday)", FMT_DATE), ("B", "In window (1/0)", "0"), ("C", "Diesel pump, p/L", FMT_P),
        ("D", "VAT %", "0"), ("E", "Diesel ex-VAT, p/L", FMT_P), ("F", "Same week a year earlier", FMT_DATE),
        ("G", "Diesel ex-VAT then, p/L", FMT_P), ("H", "Month", "mmm yyyy"), ("I", "CPI (latest if not yet published)", "0.0"),
        ("J", "CPI ratio vs a year earlier", "0.0000"), ("K", "Year-earlier price in this week's money, p/L", FMT_P),
        ("L", "Diesel rise, real, p/L", FMT_P), ("M", "Uprate to P2 month", "0.0000"),
        ("N", "Diesel used this week, m L (C2)", "0.000"), ("O", "Extra diesel spend, £m", "0.000"), ("P", "Quarter key", "0"),
        ("Q", "Electricity real change, chosen band, p/kWh", FMT_P), ("R", "Electricity if electric, m kWh (C5)", "0.000"),
        ("S", "Extra electricity cost, £m", "0.000"), ("T", "Net saving had vans been electric, £m", "0.000"),
        ("U", "Electricity price estimated?", None),
        ("V", "Pre-shock diesel in this week's money, p/L", FMT_P), ("W", "Diesel rise vs pre-shock, p/L", FMT_P),
        ("X", "Extra diesel vs pre-shock, £m", "0.000"), ("Y", "Electricity price this quarter, chosen band, p/kWh", FMT_P),
        ("Z", "Electricity rise vs pre-shock quarter, p/kWh", FMT_P), ("AA", "Extra electricity vs pre-shock, £m", "0.000"),
        ("AB", "Net saving vs pre-shock, £m", "0.000"), ("AC", "Net saving, money of the day, £m", "0.000"),
        ("AD", "Extra electricity, Very Small band, £m", "0.000"),
        ("AE", "Extra electricity, Small/Medium band, £m", "0.000"),
        ("AF", "Extra electricity, all public rapid, £m", "0.000"),
        ("AG", "Extra diesel spend, money of the day, £m", "0.000"),
    ]
    for i, (col, lab, _f) in enumerate(cols):
        c = s_wk.cell(WK0 - 1, i + 1, lab)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    s_wk.row_dimensions[WK0 - 1].height = 80
    s_wk.freeze_panes = f"C{WK0}"
    d = dt.date(2026, 1, 5)
    for i in range(n_wk):
        r = WK0 + i
        f = {
            "A": d,
            "B": f"=IF(AND(A{r}>={I['W1']},A{r}<={I['W2']}),1,0)",
            "C": f"=INDEX(Data_Diesel!$B$6:$B${dd_last},MATCH(A{r},{DD_D},0))",
            "D": f"=INDEX(Data_Diesel!$D$6:$D${dd_last},MATCH(A{r},{DD_D},0))",
            "E": f"=C{r}/(1+D{r}/100)",
            "F": f"=A{r}-364",
            "G": f"=INDEX({DD_P},MATCH(F{r},{DD_D},0))",
            "H": f"=DATE(YEAR(A{r}),MONTH(A{r}),1)",
            "I": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0)),{C['C6']})",
            "J": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(H{r},-12),{CPI_M},0)),{C['C7']})",
            "K": f"=G{r}*J{r}",
            "L": f"=E{r}-K{r}",
            "M": f"={C['C6']}/I{r}",
            "N": f"={C['C2']}",
            "O": f"=N{r}*L{r}/100*M{r}",
            "P": f"=YEAR(A{r})*10+ROUNDUP(MONTH(A{r})/3,0)",
            "Q": f"=INDEX({ELC},MATCH(P{r},{ELK},0))",
            "R": f"={C['C5']}",
            "S": f"=R{r}*Q{r}/100*M{r}",
            "T": f"=O{r}-S{r}",
            "U": f"=NOT(INDEX(Weekly!$D$8:$D$12,MATCH(P{r},{ELK},0)))",
            "V": f"={X['X2']}*I{r}/{X['X3']}",
            "W": f"=E{r}-V{r}",
            "X": f"=N{r}*W{r}/100*M{r}",
            "Y": f"=INDEX({ELP},MATCH(P{r},{ELK},0))",
            "Z": f"=Y{r}-{X['X5']}*I{r}/{X['X6']}",
            "AA": f"=R{r}*Z{r}/100*M{r}",
            "AB": f"=X{r}-AA{r}",
            "AC": f"=T{r}/M{r}",
            "AD": f"=R{r}*INDEX(Weekly!$I$8:$I$12,MATCH(P{r},{ELK},0))/100*M{r}",
            "AE": f"=R{r}*INDEX(Weekly!$O$8:$O$12,MATCH(P{r},{ELK},0))/100*M{r}",
            "AF": f"=R{r}*{X['X9']}/100*M{r}",
            "AG": f"=O{r}/M{r}",
        }
        for j, (col, _lab, fmt) in enumerate(cols):
            c = s_wk.cell(r, j + 1, f[col])
            if fmt:
                c.number_format = fmt
        d += dt.timedelta(days=7)

    # ------------------------------------------------------------ Read_me
    put(s_read, "B2", "London's vans and the 2026 oil shock", F_TITLE)
    put(s_read, "B3", f"How much extra London's diesel vans have paid for fuel since the oil shock began, and how much "
        f"they would have saved had they been electric. Built {TODAY:%d %b %Y} with DESNZ prices to w/c "
        f"{latest_week:%d %b %Y} and ONS CPI to {ref_month:%b %Y}.", F_SUB, wrap=True)
    s_read.row_dimensions[3].height = 28
    put(s_read, "B5", "Headline", F_H1)
    # wording (2026-11-13): diesel hit first, then the electric saving as "better off" - the saving is more than the
    # business diesel rise because business electricity got cheaper, so "avoided £75m of the extra costs" was loose
    put(s_read, "B6", f'="Since the oil shock began ("&TEXT({I["W1"]},"d mmmm")&" to "&TEXT({I["W2"]}+6,"d mmmm yyyy")&'
        f'"), London\'s diesel vans have paid about £"&TEXT({C["C11"]},"#,##0")&"m more for fuel than a year earlier, £"&'
        f'TEXT({C["C17"]},"#,##0")&"m of it by London\'s businesses. Had those businesses run electric vans charged on a '
        f'business electricity tariff, they would have been about £"&TEXT({C["C18"]},"#,##0")&"m better off: about £"&'
        f'TEXT({C["C19"]},"#,##0")&" per van."', F_KPI, wrap=True)
    s_read.row_dimensions[6].height = 86
    put(s_read, "B7", f'="How robust: the diesel figures rest on measured weekly pump prices; across the tests they range '
        f'from "&{D_RNG_ALL}&" (all vans). The electric figure ranges from "&Sensitivity!F20&" when one assumption is '
        f'changed at a time (mostly where vans charge), and is at least £"&TEXT(Sensitivity!F13,"#,##0")&"m with every cautious '
        f'assumption together. It is more than the businesses\' diesel rise because business electricity was "&'
        f'IF({C["C13"]}<0,"slightly cheaper","dearer")&" in real terms than a year earlier. Counting every van mainly used '
        f'for work ("&TEXT({C["C23"]},"0%")&" of London van miles): about £"&TEXT({C["C24"]},"#,##0")&"m. £ in "&'
        f'TEXT({I["P2"]},"mmmm yyyy")&" prices, excluding VAT."', F_BODY, wrap=True)
    s_read.row_dimensions[7].height = 58
    rm = [
        ("How to read this workbook", None),
        ("Step_by_step: the figures to quote first (diesel cost, electric saving, and how far each can move), then the "
         "whole estimate in ten rows and four steps, each a live link to the detail.", 1),
        ("Workings: the method in five steps, 16 inputs (3 of them just show how up to date the price data is; 2 are only for the wider work-use figure). Each step lists what goes in (with source and link) and then "
         "the sums that use it. Yellow = an assumption you can change; grey = from a source; blue = a result to quote.", 1),
        ("Sensitivity: how much the answer moves when an assumption changes, plus the few inputs only those tests use. "
         "Weekly: the workings (electricity by quarter, then one row per week). Checks: the workbook against an "
         "independent Python re-calculation.", 1),
        ("Sources: every source with its link and publication date. Data_ tabs: the raw tables.", 1),
        ("Method in one paragraph", None),
        ("DESNZ's local-authority fuel model gives the diesel London's vans used in 2024 (its latest year); we convert it to "
         "litres and scale it to diesel actually sold. Each week, the extra diesel spend = litres that week x (this week's "
         "ex-VAT pump price - the same week a year earlier, uprated by CPI). The electric comparison drives the same "
         "kilometres on electricity at a business (depot) tariff and applies that tariff's real change over the year. "
         "Net saving = extra diesel spend - extra electricity cost. 'London's businesses' = the share of London van "
         "mileage driven by vans kept by companies, partnerships and sole traders (75%).", 1),
        ("Assumptions", None),
        ("1. Price-only: this year's litres x the price change. Energy only: no charger, vehicle or maintenance costs.", 1),
        ("2. Baseline = the same week a year earlier, in real terms (T&E's EU diesel briefing method). "
         "Rise since just before the shock is a test (Sensitivity S2).", 1),
        ("3. Prices exclude VAT (businesses reclaim it) and include fuel duty (52.95p all year) and, for electricity, the "
         "Climate Change Levy.", 1),
        ("4. DESNZ's 2024 London diesel is used for 2026: van traffic has grown ~2% since and more vans are electric; the "
         "two almost cancel (+0.3%). Volumes are spread evenly over the year.", 1),
        ("5. Electric vans: 0.325 kWh per km and the same km as the diesel vans (litres / 9.95 L per 100 km), charged "
         "at the depot on a Small-band business tariff.", 1),
        ("6. A London pump premium or fleet-card discount cancels out, because only the change in price counts.", 1),
        ("What is an estimate, not data", None),
        ("2026 diesel volume: DESNZ's 2024 figure (2025 data due ~June 2027).", 1),
        ("Electricity prices for Jul-Dec 2026: DESNZ publishes Q3 on 17 Dec 2026; until then the latest real change "
         "(Q2 2026) is carried forward (Workings C15 shows how much this matters).", 1),
        ("CPI for months ONS hasn't published yet is held at the latest month.", 1),
        ("How to quote it", None),
        ("Say 'about £Xm since March' and 'London's businesses' or 'business-kept vans', 'charged on a business tariff'. "
         "Say the 2026 volume is estimated. Don't add it to the HMRC-based UK diesel premium (different method), and "
         "don't mix it with Dataforce figures.", 1),
        ("Updating", None),
        ("New DESNZ weekly prices or ONS CPI: save the new file in data/london_vans/ and run "
         "scripts/build_london_vans_simple.py --check. Or paste new rows into Data_Diesel / Data_CPI and move W2 on "
         "Workings.", 1),
        ("Changes on 11 Nov 2026", None),
        ("Simplified for reviewers: 34 inputs and 41 sums -> 16 inputs and 24 sums. The 2024 -> 2026 roll-forward (9 inputs) was dropped "
         "(+0.3%); electric km now come from litres; test-only inputs moved to Sensitivity. Headline £75.4m -> £75.0m. "
         "Then (same day) Step_by_step became a one-page summary and the full detail moved to the Workings tab; Short_version was folded into Step_by_step. The 6 Nov version is in fuel_prices/london_vans/_archive/.", 1),
    ]
    r = 9
    for text, kind in rm:
        if kind is None and r > 9:
            r += 1
        put(s_read, f"B{r}", text, F_H1 if kind is None else F_BODY, wrap=kind is not None)
        if kind:
            s_read.row_dimensions[r].height = 15 * (1 + len(text) // 140)
        r += 1

    # ------------------------------------------------------------ Step_by_step: the short logic (user 2026-11-11:
    # "step by step is too long, there's too much"). Every row is a live link to the Workings tab.
    ws = s_step
    put(ws, "B2", "Step by step: London's vans and the 2026 oil shock", F_TITLE)
    put(ws, "B3", "The whole estimate in four steps. Every number is live. The inputs and sums behind each row are on the "
        "Workings tab; blue = a result to quote.", F_SUB)
    head(ws, 5, ["#", "What", "Value", "Unit", "Where it comes from"])
    period = f'TEXT({I["W1"]},"d mmm yyyy")&" to "&TEXT({I["W2"]}+6,"d mmm yyyy")'
    steps = [
        # 2026-11-13 (user: "the figures that are robust, how much electric has saved, how much diesel drivers have
        # been affected"): the quotable figures first, each with how far it can move
        ("The figures to quote", [
            ("A", "Extra paid for diesel by London's vans, all vans", f"={C['C11']}", "£m", FMT_GBPM, True,
             f'="Measured weekly pump prices x DESNZ volume. Tests range: "&{D_RNG_ALL}&" (Sensitivity, D1-D5)."'),
            ("B", "of which by London's businesses (business-kept vans)", f"={C['C17']}", "£m", FMT_GBPM, True,
             f'="Tests range: "&{D_RNG_BIZ}&". About £"&TEXT({C["C25"]},"#,##0")&" per business van."'),
            ("C", "Better off had those businesses run electric vans", f"={C['C18']}", "£m", FMT_GBPM, True,
             f'="Charged on a business tariff. One assumption at a time: "&Sensitivity!F20&" (where vans charge '
             f'matters most). About £"&TEXT({C["C19"]},"#,##0")&" per van."'),
            ("D", "At least, with every cautious assumption together", "=Sensitivity!F13", "£m", FMT_GBPM, False,
             "Rise since just before the shock or year on year, whichever is lower; all charging at public rapid "
             "chargers; electric vans use 15% more electricity."),
        ]),
        ("1. How much diesel did London's vans buy?", [
            ("1", "Period", f"={period}", "", None, False, "T&E choice: from the oil shock to the latest complete week "
             "(change the dates on Workings W1-W2)."),
            ("2", "Diesel London's vans use in a year", f"={C['C1']}", "m litres", FMT_M, False,
             "DESNZ local fuel data for London's 33 boroughs (2024, latest year), in litres and scaled to fuel actually "
             "sold (Workings V1-V3)."),
            ("3", "Diesel bought in the period", f"={C['C9']}", "m litres", FMT_M, False, "Row 2 x the share of the year."),
        ]),
        ("2. How much more did it cost?", [
            ("4", "Average rise vs the same week a year earlier", f"={C['C10']}", "p a litre", "0.0", False,
             "DESNZ weekly pump prices, excluding VAT, after inflation (ONS CPI). Weekly tab."),
            ("5", "Extra spent on diesel, all London vans", f"={C['C11']}", "£m", FMT_GBPM, True,
             "Row 3 x row 4, worked out week by week."),
        ]),
        ("3. What if the vans had been electric?", [
            ("6", "Extra spent on electricity for the same distance", f"={C['C13']}", "£m", FMT_GBPM, False,
             "Business electricity was ~1p/kWh cheaper than a year earlier (DESNZ), so this is negative. Electric van "
             "0.325 kWh/km, small-business tariff (Workings E1-E2, P4)."),
            ("7", "Avoided by going electric, all London vans", f"={C['C14']}", "£m", FMT_GBPM, True, "Row 5 - row 6."),
        ]),
        ("4. How much of that is London's businesses?", [
            ("8", "Share of London van miles driven by business-kept vans", f"={C['C16']}", "", "0%", False,
             "DfT Van Survey 2019-20 (Workings B1-B2). Business-kept = company, partnership or sole trader."),
            ("9", "HEADLINE: avoided by London's businesses", f"={C['C18']}", "£m", FMT_GBPM, True, "Row 7 x row 8."),
            ("10", "Per business van", f"={C['C19']}", "£", "£#,##0", True,
             "Saving per km x the 15,884 miles an average London business van drives a year, for the same weeks."),
        ]),
        ("Wider definition", [
            ("", "Alternative: every van mainly used for work", f"={C['C24']}", "£m", FMT_GBPM, False,
             f"Counts vans kept by individuals but used for work too (Workings C23-C24). Instead of row 9, not added."),
        ]),
    ]
    r = 6
    for q, lines in steps:
        put(ws, f"C{r + 1}", q, F_H1)
        r += 2
        for num, lab, fml, unit, fmt, bold, where in lines:
            put(ws, f"B{r}", num, F_BOLD, align="center")
            put(ws, f"C{r}", lab, F_BOLD if bold else F_BODY)
            put(ws, f"D{r}", fml, F_BOLD if bold else F_BODY, fmt, FILL_KEY if bold else None, border=True,
                align="right")
            put(ws, f"E{r}", unit, F_NOTE)
            put(ws, f"F{r}", where, F_NOTE, wrap=True)
            ws.row_dimensions[r].height = 15 * (1 + len(where) // 95)
            r += 1
    put(ws, f"C{r + 1}", "The line to use", F_H1)
    put(ws, f"C{r + 2}", "=Read_me!B6", F_BOLD, wrap=True)
    ws.merge_cells(f"C{r + 2}:F{r + 2}")
    ws.row_dimensions[r + 2].height = 34
    ws.freeze_panes = "C6"

    # ------------------------------------------------------------ Sources
    title(s_src, "Sources", "Local copies are in data/london_vans/.")
    head(s_src, 5, ["#", "Source", "What we use from it", "Published", "Link", "Local file"])
    srcs = [
        ("DESNZ, Sub-national road transport fuel consumption statistics, 2005-2024", "Diesel LGV fuel use by London borough, 2024 (V1)",
         "30 Jun 2026", U_SUB, "subnational-road-transport-fuel-consumption-tables-2005-2024.xlsx"),
        ("DESNZ, Sub-national road transport fuel consumption: methodology summary 2024", "6.9% above fuel sales (V3)",
         "30 Jun 2026", U_METH, "subnational-road-transport-fuel-consumption-2024-methodology-report.pdf"),
        ("DESNZ, DUKES Annex A.1-A.3: calorific values and density of fuels", "Litres of diesel per ktoe (V2); net value (X11)",
         "Jul 2026", U_DUKES, "DUKES_A.1-A.3.xlsx"),
        ("DESNZ, Greenhouse gas reporting: conversion factors 2026", "Diesel van L/100km (E1); electric van kWh/km (E2)",
         "Jun 2026", U_GHG, "data/diesel_premium/ghg-conversion-factors-2026-flat-format-revised.xlsx"),
        ("DESNZ, Weekly road fuel prices (CSV, 2018 onwards)", "Diesel pump price, duty, VAT each Monday (Data_Diesel)",
         f"{latest_week + dt.timedelta(days=1):%d %b %Y}", U_PR, os.path.basename(F_PRICES)),
        ("ONS, CPI index 00: all items, 2015=100 (D7BT)", "Inflation, to put prices in real terms (Data_CPI)",
         f"{ref_month:%b %Y} figure", U_CPI, os.path.basename(F_CPI)),
        ("DESNZ, QEP Table 3.4.2: non-domestic fuel prices incl. CCL", "Business electricity price by size band (Data_Elec)",
         "29 Sep 2026", U_QEP, "table_341.xlsx"),
        ("DfT, Van statistics 2019-20 (Van Survey), VAN0411, VAN0404, VAN0211",
         "Business-kept share of London van miles; miles per van; main use (B1-B5)", "2021", U_VAN,
         "van-statistics-2019-to-2020.ods"),
        ("Zapmap, Charging Price Index", "Public rapid charging price and its change (Sensitivity X7, X8)",
         "Oct 2026 (Sep figure)", U_ZAP, ""),
        ("DfT, Road traffic statistics: region traffic by vehicle type", "London van traffic 2025, cross-check only (X12)",
         "2026", U_TRA, "region_traffic_by_vehicle_type.csv"),
    ]
    for i, (name, use, pub, url, fn) in enumerate(srcs):
        r = 6 + i
        put(s_src, f"B{r}", i + 1)
        put(s_src, f"C{r}", name, wrap=True)
        put(s_src, f"D{r}", use, F_NOTE, wrap=True)
        put(s_src, f"E{r}", pub, F_NOTE)
        put(s_src, f"F{r}", url, F_LINK, wrap=True).hyperlink = url
        put(s_src, f"G{r}", fn, F_NOTE, wrap=True)
        s_src.row_dimensions[r].height = 30

    # ------------------------------------------------------------ Checks
    py = derive(prices, cpi, boroughs, dukes, qep, vans, tr, end)
    title(s_ck, "Checks", "Workbook formulas against an independent Python re-calculation (scripts/build_london_vans_simple.py).")
    head(s_ck, 5, ["Check", "Workbook", "Python", "Difference", "OK?"])
    CK = [
        ("London 2024 ktoe: borough sum = DESNZ's Inner + Outer totals", f"=Data_Boroughs!D{db_tot}", desnz_lon_2024, 1e-6),
        ("V1 London diesel LGV 2024, ktoe", I["V1"], py["ktoe"], 1e-6),
        ("V2 litres per ktoe, m", I["V2"], py["l_per_ktoe"], 1e-9),
        ("C1 litres a year, m", C["C1"], py["lit"], 1e-6),
        ("E1 diesel van L/100km", I["E1"], py["l100"], 1e-9),
        ("C3 diesel van km a year, m", C["C3"], py["km"], 1e-6),
        ("C4 kWh a year, m", C["C4"], py["kwh"], 1e-6),
        ("C6 CPI reference", C["C6"], py["cpi_ref"], 1e-9),
        ("C8 weeks in window", C["C8"], py["weeks"], 1e-9),
        ("C9 litres in window, m", C["C9"], py["lit_win"], 1e-6),
        ("C10 average diesel rise, p/L", C["C10"], py["dd_avg"], 1e-6),
        ("C11 extra diesel spend, £m", C["C11"], py["prem_d"], 1e-6),
        ("C12 average electricity change, p/kWh", C["C12"], py["de_avg"], 1e-6),
        ("C13 extra electricity, £m", C["C13"], py["prem_e"], 1e-6),
        ("C14 net saving all vans, £m", C["C14"], py["net"], 1e-6),
        ("C15 electricity on estimated quarters, £m", C["C15"], py["e_est"], 1e-6),
        ("C16 business share", C["C16"], py["biz"], 1e-9),
        ("C18 HEADLINE business-kept, £m", C["C18"], py["headline"], 1e-6),
        ("C19 per van, £", C["C19"], py["per_van"], 1e-4),
        ("B4 privately kept vans: work share of miles", I["B4"], py["w_priv"], 1e-9),
        ("B5 business-kept vans: work share of miles", I["B5"], py["w_bus"], 1e-9),
        ("C23 work share of all London van miles", C["C23"], py["work"], 1e-9),
        ("C24 avoided by vans used for work, £m", C["C24"], py["work_saving"], 1e-6),
        ("C25 extra diesel per business van, £", C["C25"], py["per_van_d"], 1e-4),
        *[(f"Diesel test {k}, all vans £m", f"=Sensitivity!D{DS[k]}", py[k], 1e-6) for k in DS],
        ("X2 pre-shock diesel, p/L", X["X2"], py["pre_price"], 1e-9),
        ("X9 public rapid rise, p/kWh", X["X9"], py["pub_rise"], 1e-9),
        ("X13 diesel km share of DfT London van km", X["X13"], py["km_share"], 1e-9),
        *[(f"Sensitivity {k}, all vans £m", f"=Sensitivity!D{SENS[k]}", py[k], 1e-6) for k in SENS],
        ("Every week in the window has a DESNZ price (no gaps)", f"=COUNTIFS({DD_D},\">=\"&{I['W1']},{DD_D},\"<=\"&{I['W2']})",
         py["weeks"], 1e-9),
    ]
    for i, (lab, ref, val, tol) in enumerate(CK):
        r = 6 + i
        put(s_ck, f"B{r}", lab)
        put(s_ck, f"C{r}", ref if not isinstance(ref, str) or ref.startswith("=") else f"={ref}", fmt="0.0000")
        put(s_ck, f"D{r}", val, fmt="0.0000")
        put(s_ck, f"E{r}", f"=C{r}-D{r}", fmt="0.0E+00")
        put(s_ck, f"F{r}", f'=IF(ABS(E{r})<={tol},"OK","FAIL")', F_BOLD)
    n_last = 6 + len(CK) - 1
    put(s_ck, f"B{n_last + 2}", "All checks", F_BOLD)
    put(s_ck, f"F{n_last + 2}", f'=IF(COUNTIF(F6:F{n_last},"OK")={len(CK)},"ALL OK","FAIL")', F_BOLD, fill=FILL_KEY)
    put(s_ck, f"B{n_last + 3}", "Python values are for the default inputs. Change an input and the rows it touches will show "
        "FAIL - that's expected.", F_NOTE)

    wb.active = 0
    wb.save(OUT)
    print(f"wrote {OUT}: window {START} - {end} ({py['weeks']:.0f} weeks), DESNZ to {latest_week}, CPI to {ref_month:%b %Y}, "
          f"QEP to {qep[-1][0]} Q{qep[-1][1]}; {len(CK)} checks; {len(I)} rows on Workings")
    print(f"Python: headline £{py['headline']:.1f}m, all vans £{py['net']:.1f}m, extra diesel £{py['prem_d']:.1f}m, "
          f"elec £{py['prem_e']:.1f}m, per van £{py['per_van']:.0f}, low £{py['LOW'] * py['biz']:.1f}m, "
          f"km share {py['km_share']:.1%}")
    return n_last


if __name__ == "__main__":
    n_last = build()
    if "--check" in sys.argv:
        import win32com.client
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible, xl.DisplayAlerts = False, False
        try:
            book = xl.Workbooks.Open(OUT)
            xl.CalculateFull()
            book.Worksheets("Read_me").Activate()
            book.Save()
            book.Close()
        finally:
            xl.Quit()
        v = load_workbook(OUT, data_only=True)
        ck = v["Checks"]
        bad = [(ck[f"B{r}"].value, ck[f"C{r}"].value, ck[f"D{r}"].value) for r in range(6, n_last + 1)
               if ck[f"F{r}"].value != "OK"]
        errs = [(s.title, c.coordinate, c.value) for s in v.worksheets for row in s.iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("#") and c.value.endswith(("?", "!", "A"))]
        print("Excel recalculated:", ck[f"F{n_last + 2}"].value, bad or "", errs or "no Excel errors")
        print(v["Read_me"]["B6"].value)
        print(v["Read_me"]["B7"].value)
        assert not bad and not errs
