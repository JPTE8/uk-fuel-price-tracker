"""Build fuel_prices/london_vans/London_Van_Fuel_Shocks_Simple.xlsx: how much more London's diesel vans have paid
for fuel since the 2026 oil shock began, against the same weeks a year earlier.

2026-11-13 (user: "i would just do how much diesel has paid get rid of the electric analysis"): DIESEL ONLY.
The electric-van comparison (business electricity prices, public charging, the 'better off' figure, the work-use
case) is gone. The version with it is in fuel_prices/london_vans/_archive/ (*_2026-11-13_with_electric.*). The
diesel figures are unchanged by the cut: £89.8m all vans, £67.7m business-kept.

History: 3 Nov clear inputs/calculation/sources version; 6 Nov work-use case + sole-trader wording fixed;
11 Nov simplified for reviewers (one-page Step_by_step, detail on Workings); 13 Nov robust figures first, then
diesel only.

Tabs: Step_by_step (one page) -> Read_me -> Workings (each step: its inputs, then its sums) -> Sensitivity ->
Weekly -> Checks -> Sources -> Data_ tabs. Every number on Workings is a formula back to an input above it or a
Data_ tab.

stdlib + openpyxl only (pandas is blocked by app control here). Inputs:
  - DESNZ weekly road fuel prices and ONS CPI: read fresh from data/london_vans/ (newest files).
  - DESNZ sub-national borough fuel, DUKES, Van Survey: the values the original build extracted, read from
    London_Van_Fuel_Shocks.xlsx's Src_ sheets; the sub-national 2024 sheet is re-read from the raw xlsx and must match.

    uv run --no-project --with openpyxl --with pywin32 python scripts/build_london_vans_simple.py --check

--check opens the file in a hidden Excel, recalculates, saves (so the values are cached) and compares every
Checks row with the Python re-derivation below.
"""
import csv
import datetime as dt
import glob
import os
import sys

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA = os.path.join(ROOT, "data", "london_vans")
OLD = os.path.join(ROOT, "fuel_prices/london_vans/London_Van_Fuel_Shocks.xlsx")
OUT = os.environ.get("LV_OUT") or os.path.join(ROOT, "fuel_prices/london_vans/London_Van_Fuel_Shocks_Simple.xlsx")

SHEET = "Workings"
START = dt.date(2026, 3, 2)
END_DEFAULT = dt.date(2026, 10, 26)     # last week counted (w/c 26 Oct = to 1 Nov)
TODAY = dt.date(2026, 11, 13)
K1 = 1.609344                           # km in a mile
GHG_VAN = (0.25716, 2.58354)            # DESNZ GHG 2026: diesel van kg CO2e/km, diesel kg CO2e/litre
DUKES_EXCESS = 0.069                    # DESNZ sub-national methodology 2024, p5
TOE_GJ = 41.868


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
    vs = wb["Src_VanSurvey"]
    vans = {"priv": vs["C6"].value, "bus": vs["C7"].value, "bus_avg": vs["C10"].value}
    return boroughs, desnz_lon_2024, dukes, vans


def verify_raw(boroughs):
    """Re-read the raw sub-national xlsx and confirm the borough values."""
    sw = load_workbook(os.path.join(DATA, "subnational-road-transport-fuel-consumption-tables-2005-2024.xlsx"),
                       read_only=True, data_only=True)["2024"]
    rows = list(sw.iter_rows(values_only=True))
    hdr = [str(c).replace("\n", "").strip() if c else "" for c in rows[3]]
    ic, idl = hdr.index("Local Authority Code"), hdr.index("Diesel LGV total")
    raw = {r[ic]: r[idl] for r in rows[4:] if r[ic] and str(r[ic]).startswith("E09")}
    assert len(raw) == 33
    for code, _a, _n, v in boroughs:
        assert abs(raw[code] - v) < 1e-9, code


# ================================================================ Python re-derivation (for Checks)
def derive(prices, cpi, boroughs, dukes, vans, end):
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
    lit_wk, km_wk = lit / 365 * 7, km / 365 * 7

    pre_price = sum(P[START - dt.timedelta(days=7 * k)] for k in range(1, 5)) / 4
    last_pre = START - dt.timedelta(days=7)
    pre_cpi = cpi_at(dt.date(last_pre.year, last_pre.month, 1))

    t = dict.fromkeys(["weeks", "lit", "dd", "prem_d", "prem_dp", "prem_d_nom"], 0.0)
    w = START
    while w <= end:
        m = dt.date(w.year, w.month, 1)
        c, rt = cpi_at(m), ratio(m)
        dd = P[w] - P[w - dt.timedelta(days=364)] * rt
        defl = cpi[ref] / c
        prem_d = lit_wk * dd / 100 * defl
        t["weeks"] += 1
        t["lit"] += lit_wk
        t["dd"] += dd
        t["prem_d"] += prem_d
        t["prem_dp"] += lit_wk * (P[w] - pre_price * c / pre_cpi) / 100 * defl
        t["prem_d_nom"] += prem_d / defl
        w += dt.timedelta(days=7)
    biz = vans["bus"] / (vans["bus"] + vans["priv"])
    return {
        "ktoe": ktoe, "l_per_ktoe": l_per_ktoe, "lit": lit, "l100": l100, "km": km,
        "cpi_ref": cpi[ref], "weeks": t["weeks"], "lit_win": t["lit"], "dd_avg": t["dd"] / t["weeks"],
        "prem_d": t["prem_d"], "biz": biz, "prem_biz": t["prem_d"] * biz,
        "per_van": t["prem_d"] / km_wk * vans["bus_avg"] * K1 * 7 / 365,
        "pre_price": pre_price,
        "D1": t["prem_d"], "D2": t["prem_dp"], "D3": t["prem_d"] * (1 + DUKES_EXCESS),
        "D4": t["prem_d"] * dukes["gcv"] / dukes["ncv"], "D5": t["prem_d_nom"],
    }


# ================================================================ styling
INK, INK_2, MUTED, ACCENT = "1A1A19", "52514E", "8A8983", "0B4F6C"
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
THIN = Side(style="thin", color="DCDCD6")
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
U_GHG = "https://www.gov.uk/government/collections/government-conversion-factors-for-company-reporting"
U_VAN = "https://www.gov.uk/government/statistics/van-statistics-2019-to-2020"
U_PR = "https://www.gov.uk/government/statistics/weekly-road-fuel-prices"
U_CPI = "https://www.ons.gov.uk/economy/inflationandpriceindices/timeseries/d7bt/mm23"


# ================================================================ build
def build():
    prices = load_prices()
    cpi = load_cpi()
    boroughs, desnz_lon_2024, dukes, vans = load_old()
    verify_raw(boroughs)
    latest_week = prices[-1][0]
    ref_month = max(cpi)
    end = END_DEFAULT if latest_week > END_DEFAULT else latest_week

    s_step = sheet("Step_by_step", [2, 5, 52, 14, 10, 80], ACCENT)
    s_read = sheet("Read_me", [2, 110], ACCENT)
    s_calc = sheet(SHEET, [2, 6, 58, 14, 13, 82, 8], "4A3AA7")
    s_sens = sheet("Sensitivity", [2, 6, 56, 16, 11, 18, 52, 8], ACCENT)
    s_wk = sheet("Weekly", [12] + [11] * 18, "4A3AA7")
    s_ck = sheet("Checks", [2, 58, 16, 16, 12, 8], "70AD47")
    s_src = sheet("Sources", [2, 4, 62, 60, 16, 70, 44], "8A8983")
    s_dd = sheet("Data_Diesel", [13, 11, 9, 7, 12], "8A8983")
    s_dc = sheet("Data_CPI", [12, 10], "8A8983")
    s_db = sheet("Data_Boroughs", [12, 14, 28, 12], "8A8983")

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

    # ------------------------------------------------------------ Workings
    ws = s_calc
    title(ws, "Workings: every input and sum behind the Step_by_step tab",
          "Four steps. Each lists its inputs first, then the sums that use them. Yellow = an assumption you can change. "
          "Grey = a figure from a source (link on the right). White = worked out. Blue = a result to quote. "
          "Inputs used only by the tests are on the Sensitivity tab.")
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

    section("Step 2. How much did the price change? (worked out week by week on the Weekly tab)")
    sub("What goes in")
    inp("P1", "Diesel pump prices: latest week in the data", f"=MAX({DD_D})", "date", False,
        "DESNZ weekly road fuel prices, UK average diesel each Monday (Data_Diesel tab). VAT is taken off (businesses "
        "reclaim it); fuel duty stays in.", U_PR, FMT_DATE)
    inp("P2", "Inflation (CPI): latest month in the data", f"=INDEX({CPI_M},COUNT({CPI_V}))", "month", False,
        "ONS consumer prices index D7BT (Data_CPI tab). Last year's prices are raised by inflation, so only the real "
        "rise counts. All £ are in this month's money; later months are held at its level.", U_CPI, "mmm yyyy")
    sub("The sum")
    calc("C3", "Inflation index, latest month (P2)", f"=INDEX({CPI_V},COUNT({CPI_V}))", "index",
         "Used to put every week's £ into P2's prices.", "0.0")
    calc("C4", "Inflation over the latest 12 months", f"={C['C3']}/INDEX({CPI_V},COUNT({CPI_V})-12)", "ratio",
         "Used for months ONS hasn't published yet.", "0.0000")

    WK0 = 7
    n_wk = 0
    d = dt.date(2026, 1, 5)
    while d <= latest_week:
        n_wk += 1
        d += dt.timedelta(days=7)
    wk_last = WK0 + n_wk - 1
    WC = lambda col: f"Weekly!${col}${WK0}:${col}${wk_last}"
    WIN = WC("B")
    S = lambda col: f"SUMIFS({WC(col)},{WIN},1)"

    section("Step 3. Add up every week from W1 to W2 (one row per week on the Weekly tab)")
    sub("The sum")
    calc("C5", "Weeks counted", f"=COUNTIF({WIN},1)", "weeks", "W1 to W2.", "0")
    calc("C6", "Diesel London's vans bought in those weeks", f"={S('N')}", "m litres", "C2 x weeks.", FMT_M)
    calc("C7", "Average rise in the diesel price vs the same week a year earlier", f"=AVERAGEIFS({WC('L')},{WIN},1)",
         "p per litre", "Excl. VAT, after inflation.", "0.0")
    calc("C8", "Extra spent on diesel, all London vans", f"={S('O')}", "£m",
         "Each week: litres x price rise. Added up.", FMT_GBPM, key=True)

    section("Step 4. How much of that fell on London's businesses?")
    sub("What goes in")
    inp("B1", "Miles a year driven by business-kept vans in London", vans["bus"], "bn miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, business-kept: vans kept by a company, partnership or sole "
        "trader (report p5). The survey is the latest there is.", U_VAN, "0.000")
    inp("B2", "Miles a year driven by privately kept vans in London", vans["priv"], "bn miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, privately kept (by individuals). 'Unknown' keepership is left "
        "out, as DfT does.", U_VAN, "0.000")
    inp("B3", "Miles a year by an average London business van", vans["bus_avg"], "miles", False,
        "DfT Van Survey 2019-20, table VAN0411, London, business-kept average.", U_VAN, "#,##0")
    inp("E1", "Average diesel van fuel use", f"={GHG_VAN[0]}/{GHG_VAN[1]}*100", "L per 100km", False,
        f"DESNZ greenhouse gas conversion factors 2026, diesel van average: {GHG_VAN[0]} kg CO2e per km / "
        f"{GHG_VAN[1]} kg CO2e per litre x 100. Only for the per-van figure.", U_GHG, "0.00")
    sub("The sum")
    calc("C9", "Business share of London van miles", f"={I['B1']}/({I['B1']}+{I['B2']})", "%", "B1 / (B1 + B2).",
         FMT_PCT)
    calc("C10", "Extra spent on diesel, London's businesses", f"={C['C8']}*{C['C9']}", "£m", "C8 x C9.", FMT_GBPM,
         key=True)
    calc("C11", "Kilometres London's diesel vans drive a year", f"={C['C1']}/{I['E1']}*100", "m km a year",
         "C1 / E1 x 100.", "#,##0")
    calc("C12", "Extra spent on diesel per business van", f"={C['C8']}/({C['C11']}/365*7)*{I['B3']}*{K1}*7/365",
         "£ per van", "Extra per km (C8 / the km driven per week x weeks) x the km an average business van drives in the "
         "same weeks (B3 x 1.609 km a mile).", "£#,##0", key=True)
    calc("C13", "Per day, London's businesses", f"={C['C10']}/({C['C5']}*7)", "£m a day", "C10 / days.",
         "£0.00\"m\"")
    calc("C14", "Range across the tests, London's businesses", "=Sensitivity!F13", "£m", "Sensitivity tab.", None,
         key=True)
    ws.freeze_panes = "D6"

    # ------------------------------------------------------------ Sensitivity
    sw = s_sens
    title(sw, "Sensitivity: how much does the diesel figure move?",
          "Each test changes ONE choice from the central case. The weekly pump prices themselves are measured, so only "
          "the volume, the baseline and the inflation choices can move it. The inputs only these tests use are below.")
    X = {}
    xsec, xsub, xinp, xcalc, xst = step_writer(sw, "Sensitivity", X, 15)
    xsec("Inputs used only by the tests above")
    xsub("Rise since just before the shock (test D2)")
    xinp("X1", "Weeks before the shock to average", 4, "weeks", True,
         "T&E choice. The headline compares with the same week a year earlier instead.", fmt="0")
    xcalc("X2", "Diesel price just before the shock, excl. VAT",
          f"=AVERAGEIFS({DD_P},{DD_D},\">=\"&({I['W1']}-7*{X['X1']}),{DD_D},\"<\"&{I['W1']})", "p per litre",
          "Average of the X1 weeks before W1 (Data_Diesel tab).", FMT_P)
    xcalc("X3", "Inflation index in the month of those weeks",
          f"=IFERROR(INDEX({CPI_V},MATCH(DATE(YEAR({I['W1']}-7),MONTH({I['W1']}-7),1),{CPI_M},0)),{C['C3']})", "index",
          "February 2026 for a 2 March start.", "0.0")
    xsub("Net calorific value (test D4)")
    xinp("X4", "Energy in one tonne of diesel, 'gross' value (as in V2)", dukes["gcv"], "GJ", False,
         "DESNZ, DUKES Annex A.1: row 'White diesel', 2025.", U_DUKES, "0.000")
    xinp("X5", "Energy in one tonne of diesel, 'net' value", dukes["ncv"], "GJ", False,
         "DESNZ, DUKES Annex A.2: row 'White diesel', 2025.", U_DUKES, "0.000")

    head(sw, 5, ["#", "Test", "All London vans", "vs central", "London's businesses", "What changes"])
    c8 = C["C8"]
    tests = [
        ("D1", "Central", f"={c8}", "Year on year, real terms, DESNZ volume scaled to fuel sales."),
        ("D2", "Rise since just before the shock", f"={S('R')}", "Diesel vs the X1 weeks before W1, uprated by inflation."),
        ("D3", "Diesel volume as DESNZ publishes it", f"={c8}*(1+{I['V3']})", "No scaling to fuel sales (+6.9%)."),
        ("D4", "Net instead of gross calorific value", f"={c8}*{X['X4']}/{X['X5']}", "X4 / X5."),
        ("D5", "Money of the day (not uprated to P2's prices)", f"={S('S')}", ""),
    ]
    DS = {}
    for i, (sid, lab, fml, what) in enumerate(tests):
        r = 6 + i
        DS[sid] = r
        put(sw, f"B{r}", sid, F_BOLD)
        put(sw, f"C{r}", lab, F_BOLD if sid == "D1" else F_BODY)
        put(sw, f"D{r}", fml, fmt=FMT_GBPM, border=True)
        put(sw, f"E{r}", f"=D{r}/$D$6-1", fmt="+0%;-0%;0%", border=True)
        put(sw, f"F{r}", f"=D{r}*{C['C9']}", F_BOLD, FMT_GBPM, FILL_KEY if sid == "D1" else None, border=True)
        put(sw, f"G{r}", what, F_NOTE)
    assert max(DS.values()) == 10
    put(sw, "C13", "Range across the tests", F_BOLD)
    for c in "DF":
        put(sw, f"{c}13", f'=TEXT(MIN({c}6:{c}10),"£#,##0")&"m to "&TEXT(MAX({c}6:{c}10),"£#,##0")&"m"', F_BOLD,
            border=True, align="right")
    put(sw, "C14", "Every test is at or above the central figure except D5 (prices of the day), so 'about £Xm' is "
        "cautious.", F_NOTE)
    RNG_ALL, RNG_BIZ = "Sensitivity!D13", "Sensitivity!F13"

    # ------------------------------------------------------------ Weekly
    put(s_wk, "A2", "Workings: diesel week by week", F_TITLE)
    put(s_wk, "A3", "Column B = 1 for weeks inside W1-W2 (Workings); Workings Step 3 adds those rows up. £m are in the "
        "P2 month's prices unless the column says otherwise.", F_SUB)
    cols = [
        ("A", "Week (Monday)", FMT_DATE), ("B", "In window (1/0)", "0"), ("C", "Diesel pump, p/L", FMT_P),
        ("D", "VAT %", "0"), ("E", "Diesel ex-VAT, p/L", FMT_P), ("F", "Same week a year earlier", FMT_DATE),
        ("G", "Diesel ex-VAT then, p/L", FMT_P), ("H", "Month", "mmm yyyy"), ("I", "CPI (latest if not yet published)", "0.0"),
        ("J", "CPI ratio vs a year earlier", "0.0000"), ("K", "Year-earlier price in this week's money, p/L", FMT_P),
        ("L", "Diesel rise, real, p/L", FMT_P), ("M", "Uprate to P2 month", "0.0000"),
        ("N", "Diesel used this week, m L (C2)", "0.000"), ("O", "Extra diesel spend, £m", "0.000"),
        ("P", "Pre-shock diesel in this week's money, p/L (test D2)", FMT_P), ("Q", "Diesel rise vs pre-shock, p/L", FMT_P),
        ("R", "Extra diesel vs pre-shock, £m", "0.000"), ("S", "Extra diesel spend, money of the day, £m (test D5)", "0.000"),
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
            "I": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0)),{C['C3']})",
            "J": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(H{r},-12),{CPI_M},0)),{C['C4']})",
            "K": f"=G{r}*J{r}",
            "L": f"=E{r}-K{r}",
            "M": f"={C['C3']}/I{r}",
            "N": f"={C['C2']}",
            "O": f"=N{r}*L{r}/100*M{r}",
            "P": f"={X['X2']}*I{r}/{X['X3']}",
            "Q": f"=E{r}-P{r}",
            "R": f"=N{r}*Q{r}/100*M{r}",
            "S": f"=O{r}/M{r}",
        }
        for j, (col, _lab, fmt) in enumerate(cols):
            c = s_wk.cell(r, j + 1, f[col])
            if fmt:
                c.number_format = fmt
        d += dt.timedelta(days=7)

    # ------------------------------------------------------------ Read_me
    put(s_read, "B2", "London's diesel vans and the 2026 oil shock", F_TITLE)
    put(s_read, "B3", f"How much more London's diesel vans have paid for fuel since the oil shock began, against the same "
        f"weeks a year earlier. Built {TODAY:%d %b %Y} with DESNZ prices to w/c {latest_week:%d %b %Y} and ONS CPI to "
        f"{ref_month:%b %Y}.", F_SUB, wrap=True)
    s_read.row_dimensions[3].height = 28
    put(s_read, "B5", "Headline", F_H1)
    put(s_read, "B6", f'="Since the oil shock began ("&TEXT({I["W1"]},"d mmmm")&" to "&TEXT({I["W2"]}+6,"d mmmm yyyy")&'
        f'"), London\'s diesel vans have paid about £"&TEXT({C["C8"]},"#,##0")&"m more for fuel than in the same weeks a '
        f'year earlier, £"&TEXT({C["C10"]},"#,##0")&"m of it by London\'s businesses: about £"&TEXT({C["C12"]},"#,##0")&'
        f'" per business van."', F_KPI, wrap=True)
    s_read.row_dimensions[6].height = 66
    put(s_read, "B7", f'="How robust: it rests on measured weekly pump prices (DESNZ) and DESNZ\'s own estimate of the '
        f'diesel London\'s vans use. Across the tests it ranges from "&{RNG_ALL}&" for all vans and "&{RNG_BIZ}&" for '
        f'businesses; every test except prices of the day is above the central figure. £ in "&TEXT({I["P2"]},"mmmm yyyy")&'
        f'" prices, excluding VAT (businesses reclaim it)."', F_BODY, wrap=True)
    s_read.row_dimensions[7].height = 44
    rm = [
        ("How to read this workbook", None),
        ("Step_by_step: the figures to quote, then the whole estimate in a few rows, each a live link to the detail.", 1),
        ("Workings: the method in four steps. Each step lists what goes in (with source and link) and then the sums that "
         "use it. Yellow = an assumption you can change; grey = from a source; blue = a result to quote.", 1),
        ("Sensitivity: how much the figure moves when a choice changes, plus the few inputs only those tests use. "
         "Weekly: one row per week. Checks: the workbook against an independent Python re-calculation.", 1),
        ("Sources: every source with its link and publication date. Data_ tabs: the raw tables.", 1),
        ("Method in one paragraph", None),
        ("DESNZ's local-authority fuel model gives the diesel London's vans used in 2024 (its latest year); we convert it to "
         "litres and scale it to diesel actually sold. Each week, the extra spend = litres that week x (this week's ex-VAT "
         "pump price - the same week a year earlier, uprated by CPI). 'London's businesses' = the share of London van "
         "mileage driven by vans kept by companies, partnerships and sole traders (75%, DfT Van Survey 2019-20).", 1),
        ("Assumptions", None),
        ("1. Price-only: this year's litres x the price change. Vans are assumed not to have cut their driving.", 1),
        ("2. Baseline = the same week a year earlier, in real terms (T&E's EU diesel briefing method). "
         "Rise since just before the shock is a test (Sensitivity D2).", 1),
        ("3. Prices exclude VAT (businesses reclaim it) and include fuel duty (52.95p all year).", 1),
        ("4. DESNZ's 2024 London diesel is used for 2026: van traffic has grown ~2% since and more vans are electric; the "
         "two almost cancel (+0.3%). Volumes are spread evenly over the year.", 1),
        ("5. Pump prices are UK averages. A London pump premium or fleet-card discount cancels out, because only the "
         "change in price counts.", 1),
        ("What is an estimate, not data", None),
        ("2026 diesel volume: DESNZ's 2024 figure (2025 data due ~June 2027).", 1),
        ("The business share is from the 2019-20 Van Survey, the latest. London's van fleet has become more "
         "company-owned since (DVLA: 46% -> 53% of vans), so 75% is probably on the low side.", 1),
        ("CPI for months ONS hasn't published yet is held at the latest month.", 1),
        ("How to quote it", None),
        ("Say 'about £Xm since March' and 'London's businesses' or 'business-kept vans'. Say the 2026 volume is "
         "estimated. Don't add it to the HMRC-based UK diesel premium (different method), and don't mix it with "
         "Dataforce figures.", 1),
        ("Updating", None),
        ("New DESNZ weekly prices or ONS CPI: save the new file in data/london_vans/ and run "
         "scripts/build_london_vans_simple.py --check. Or paste new rows into Data_Diesel / Data_CPI and move W2 on "
         "Workings.", 1),
        ("Changes", None),
        ("13 Nov 2026: diesel only. The electric-van comparison was removed at the user's request; the version with it "
         "is in fuel_prices/london_vans/_archive/. The diesel figures did not change.", 1),
    ]
    r = 9
    for text, kind in rm:
        if kind is None and r > 9:
            r += 1
        put(s_read, f"B{r}", text, F_H1 if kind is None else F_BODY, wrap=kind is not None)
        if kind:
            s_read.row_dimensions[r].height = 15 * (1 + len(text) // 140)
        r += 1

    # ------------------------------------------------------------ Step_by_step: one page
    ws = s_step
    put(ws, "B2", "Step by step: London's diesel vans and the 2026 oil shock", F_TITLE)
    put(ws, "B3", "Every number is live. The inputs and sums behind each row are on the Workings tab; blue = a result "
        "to quote.", F_SUB)
    head(ws, 5, ["#", "What", "Value", "Unit", "Where it comes from"])
    period = f'TEXT({I["W1"]},"d mmm yyyy")&" to "&TEXT({I["W2"]}+6,"d mmm yyyy")'
    steps = [
        ("The figures to quote", [
            ("A", "Extra paid for diesel by London's vans, all vans", f"={C['C8']}", "£m", FMT_GBPM, True,
             f'="Measured weekly pump prices x DESNZ volume. Tests range: "&{RNG_ALL}&" (Sensitivity tab)."'),
            ("B", "of which by London's businesses (business-kept vans)", f"={C['C10']}", "£m", FMT_GBPM, True,
             f'="Tests range: "&{RNG_BIZ}&"."'),
            ("C", "Per business van", f"={C['C12']}", "£", "£#,##0", True,
             "Extra per km x the 15,884 miles an average London business van drives a year, for the same weeks."),
        ]),
        ("1. How much diesel did London's vans buy?", [
            ("1", "Period", f"={period}", "", None, False, "T&E choice: from the oil shock to the latest complete week "
             "(change the dates on Workings W1-W2)."),
            ("2", "Diesel London's vans use in a year", f"={C['C1']}", "m litres", FMT_M, False,
             "DESNZ local fuel data for London's 33 boroughs (2024, latest year), in litres and scaled to fuel actually "
             "sold (Workings V1-V3)."),
            ("3", "Diesel bought in the period", f"={C['C6']}", "m litres", FMT_M, False, "Row 2 x the share of the year."),
        ]),
        ("2. How much more did it cost?", [
            ("4", "Average rise vs the same week a year earlier", f"={C['C7']}", "p a litre", "0.0", False,
             "DESNZ weekly pump prices, excluding VAT, after inflation (ONS CPI). Weekly tab."),
            ("5", "Extra spent on diesel, all London vans", f"={C['C8']}", "£m", FMT_GBPM, True,
             "Row 3 x row 4, worked out week by week."),
        ]),
        ("3. How much of that fell on London's businesses?", [
            ("6", "Share of London van miles driven by business-kept vans", f"={C['C9']}", "", "0%", False,
             "DfT Van Survey 2019-20 (Workings B1-B2). Business-kept = company, partnership or sole trader."),
            ("7", "Extra spent on diesel by London's businesses", f"={C['C10']}", "£m", FMT_GBPM, True, "Row 5 x row 6."),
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
        ("DESNZ, DUKES Annex A.1-A.3: calorific values and density of fuels", "Litres of diesel per ktoe (V2); net value (X5)",
         "Jul 2026", U_DUKES, "DUKES_A.1-A.3.xlsx"),
        ("DESNZ, Weekly road fuel prices (CSV, 2018 onwards)", "Diesel pump price, duty, VAT each Monday (Data_Diesel)",
         f"{latest_week + dt.timedelta(days=1):%d %b %Y}", U_PR, os.path.basename(F_PRICES)),
        ("ONS, CPI index 00: all items, 2015=100 (D7BT)", "Inflation, to put prices in real terms (Data_CPI)",
         f"{ref_month:%b %Y} figure", U_CPI, os.path.basename(F_CPI)),
        ("DfT, Van statistics 2019-20 (Van Survey), VAN0411",
         "Business-kept share of London van miles; miles per business van (B1-B3)", "2021", U_VAN,
         "van-statistics-2019-to-2020.ods"),
        ("DESNZ, Greenhouse gas reporting: conversion factors 2026", "Diesel van L/100km, for the per-van figure (E1)",
         "Jun 2026", U_GHG, ""),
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
    py = derive(prices, cpi, boroughs, dukes, vans, end)
    title(s_ck, "Checks", "Workbook formulas against an independent Python re-calculation (scripts/build_london_vans_simple.py).")
    head(s_ck, 5, ["Check", "Workbook", "Python", "Difference", "OK?"])
    CK = [
        ("London 2024 ktoe: borough sum = DESNZ's Inner + Outer totals", f"=Data_Boroughs!D{db_tot}", desnz_lon_2024, 1e-6),
        ("V1 London diesel LGV 2024, ktoe", I["V1"], py["ktoe"], 1e-6),
        ("V2 litres per ktoe, m", I["V2"], py["l_per_ktoe"], 1e-9),
        ("C1 litres a year, m", C["C1"], py["lit"], 1e-6),
        ("C3 CPI reference", C["C3"], py["cpi_ref"], 1e-9),
        ("C5 weeks in window", C["C5"], py["weeks"], 1e-9),
        ("C6 litres in window, m", C["C6"], py["lit_win"], 1e-6),
        ("C7 average diesel rise, p/L", C["C7"], py["dd_avg"], 1e-6),
        ("C8 extra diesel spend, all vans, £m", C["C8"], py["prem_d"], 1e-6),
        ("C9 business share", C["C9"], py["biz"], 1e-9),
        ("C10 extra diesel spend, businesses, £m", C["C10"], py["prem_biz"], 1e-6),
        ("E1 diesel van L/100km", I["E1"], py["l100"], 1e-9),
        ("C11 diesel van km a year, m", C["C11"], py["km"], 1e-6),
        ("C12 per business van, £", C["C12"], py["per_van"], 1e-4),
        ("X2 pre-shock diesel, p/L", X["X2"], py["pre_price"], 1e-9),
        *[(f"Test {k}, all vans £m", f"=Sensitivity!D{DS[k]}", py[k], 1e-6) for k in DS],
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
    print(f"wrote {OUT}: window {START} - {end} ({py['weeks']:.0f} weeks), DESNZ to {latest_week}, CPI to {ref_month:%b %Y}; "
          f"{len(CK)} checks; {len(I)} rows on Workings")
    print(f"Python: extra diesel all vans £{py['prem_d']:.1f}m, businesses £{py['prem_biz']:.1f}m, per business van "
          f"£{py['per_van']:.0f}, tests £{min(py[k] for k in DS):.1f}m - £{max(py[k] for k in DS):.1f}m")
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
            book.Worksheets("Step_by_step").Activate()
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
