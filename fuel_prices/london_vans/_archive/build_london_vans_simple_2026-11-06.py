"""Build fuel_prices/london_vans/London_Van_Fuel_Shocks_Simple.xlsx: the easy-to-follow, live-formula version of
the London vans / 2026 oil shock analysis (user's request 2026-11-03: "clear inputs and
calculation and sources").

Same method and same answer as London_Van_Fuel_Shocks.xlsx (see its NOTES), laid out as
Short_version -> Read_me -> Step_by_step (each step: its inputs, then its sums) -> Electricity -> Weekly -> Sensitivity ->
Checks -> Sources, with the raw tables on Data_ tabs. Every number on Step_by_step is a formula
back to an input above it or a Data_ tab.

stdlib + openpyxl only (pandas is blocked by app control on this machine, so the original
build_london_vans.py can no longer run here). Inputs:
  - DESNZ weekly road fuel prices and ONS CPI: read fresh from data/london_vans/ (newest files).
  - Everything else (DESNZ sub-national borough fuel, DUKES, DfT traffic, VEH1103a, QEP 3.4.2,
    Van Survey): the values the original build extracted from the raw files, read from
    London_Van_Fuel_Shocks.xlsx's Src_ sheets. The sub-national 2024 sheet and QEP are re-read
    from the raw xlsx files here and must match.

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

SHEET = "Step_by_step"     # inputs and sums together (was separate Inputs + Calculation tabs until 2026-11-05)
BANDS = ["Very Small", "Small", "Small/Medium", "Medium"]
START = dt.date(2026, 3, 2)
END_DEFAULT = dt.date(2026, 10, 26)     # last COMPLETE DESNZ week at build time (w/c 2 Nov runs to 8 Nov)
TODAY = dt.date(2026, 11, 3)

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
    fleet = [r[:7] for r in wb["Src_Fleet"].iter_rows(min_row=7, values_only=True) if r[0] and r[1] >= 2024]
    qep = [(r[0], r[1], *r[3:7]) for r in wb["Src_Elec"].iter_rows(min_row=7, max_row=60, max_col=7, values_only=True)
           if isinstance(r[0], int) and r[0] >= 2024]
    vs = wb["Src_VanSurvey"]
    vans = {"priv": vs["C6"].value, "bus": vs["C7"].value, "bus_avg": vs["C10"].value}
    return boroughs, desnz_lon_2024, dukes, tr, fleet, qep, vans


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
def derive(prices, cpi, boroughs, dukes, tr, fleet, qep, vans, end):
    P = {d: pump / (1 + vat / 100) for d, pump, _duty, vat in prices}
    ref = max(cpi)
    ratio_latest = cpi[ref] / cpi[dt.date(ref.year - 1, ref.month, 1)]
    cpi_at = lambda m: cpi.get(m, cpi[ref])

    def ratio(m):
        return cpi[m] / cpi[dt.date(m.year - 1, m.month, 1)] if m in cpi else ratio_latest

    K1 = 1.609344
    ktoe = sum(b[3] for b in boroughs)
    avg = lambda y, i: sum(r[i] for r in fleet if r[1] == y) / sum(r[6] for r in fleet if r[1] == y)
    bev24, bev26, pet24, pet26 = avg(2024, 5), avg(2026, 5), avg(2024, 3), avg(2026, 3)
    dkm24 = tr[2024] / 1e9 * K1 * (1 - 0.0294 - pet24)
    dkm26 = tr[2025] / 1e9 * K1 * (1 - 0.0294 * bev26 / bev24 - pet26)
    ktoe26 = ktoe * dkm26 / dkm24
    lit26 = ktoe26 * 41.868 / dukes["gcv"] * dukes["lpt"] / 1000 / 1.069
    lit_wk, km_wk = lit26 / 365 * 7, dkm26 * 1000 / 365 * 7
    kwh_wk = dkm26 * 1000 * 0.32519 / 365 * 7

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
                       "e_pub", "prem_dp", "e_est"], 0.0)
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
        "ktoe": ktoe, "ktoe26": ktoe26, "dkm26": dkm26, "lit26": lit26, "kwh26": dkm26 * 1000 * 0.32519,
        "weeks": t["weeks"], "lit_win": t["lit"], "dd_avg": t["dd"] / t["weeks"], "de_avg": t["de"] / t["weeks"],
        "prem_d": t["prem_d"], "prem_e": t["prem_e"], "net": t["net"], "biz": biz, "headline": t["net"] * biz,
        "per_van": t["net"] / km_wk * vans["bus_avg"] * K1 * 7 / 365, "e_est": t["e_est"],
        "cpi_ref": cpi[ref], "pre_price": pre_price, "pub_rise": pub_rise,
    }
    gh = 0.25716 / 2.58354 * 100
    sens = {
        "S1": t["net"], "S2": t["netp"], "S3": t["prem_d"] * 1.069 - t["prem_e"],
        "S4": t["prem_d"] * dukes["gcv"] / dukes["ncv"] - t["prem_e"],
        "S5": t["prem_d"] * (dkm26 * gh * 10 / lit26) - t["prem_e"],
        "S6": t["prem_d"] - t["e_vs"], "S7": t["prem_d"] - t["e_sm"],
        "S8": t["prem_d"] - (0.5 * t["prem_e"] + 0.5 * t["e_pub"]), "S9": t["prem_d"] - t["e_pub"],
        "S10": t["prem_d"] - 1.15 * t["prem_e"], "S11": t["nom"],
        "LOW": min(t["prem_d"], t["prem_dp"]) - 1.15 * t["e_pub"],
        "HIGH": t["prem_d"] * 1.069 * dukes["gcv"] / dukes["ncv"] - t["prem_e"],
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


# ================================================================ build
def build():
    prices = load_prices()
    cpi = load_cpi()
    boroughs, desnz_lon_2024, dukes, tr, fleet, qep, vans = load_old()
    verify_raw(boroughs, qep)
    latest_week = prices[-1][0]
    ref_month = max(cpi)
    end = END_DEFAULT if latest_week > END_DEFAULT else latest_week

    s_short = sheet("Short_version", [2, 5, 66, 14, 12, 52], ACCENT)
    s_read = sheet("Read_me", [2, 110], ACCENT)
    s_calc = sheet(SHEET, [2, 6, 58, 14, 13, 82, 8], ACCENT)
    s_el = sheet("Electricity", [2, 12, 9, 10, 11, 9, 10, 10, 9, 10, 10, 9, 10, 10, 9, 10, 10, 9, 10, 10], ACCENT)
    s_wk = sheet("Weekly", [12] + [11] * 34, ACCENT)
    s_sens = sheet("Sensitivity", [2, 6, 84, 16, 11, 18], ACCENT)
    s_ck = sheet("Checks", [2, 58, 16, 16, 12, 8], "70AD47")
    s_src = sheet("Sources", [2, 4, 62, 60, 16, 70, 44], "8A8983")
    s_dd = sheet("Data_Diesel", [13, 11, 9, 7, 12], "8A8983")
    s_dc = sheet("Data_CPI", [12, 10], "8A8983")
    s_de = sheet("Data_Elec", [8, 8, 9, 12, 12, 12, 12], "8A8983")
    s_df = sheet("Data_Fleet", [26, 7, 5, 11, 11, 13, 11], "8A8983")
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

    title(s_df, "DfT VEH1103a: UK licensed light goods vehicles by fuel (thousands)", "Road-using vehicles, end of quarter.")
    head(s_df, 5, ["Quarter", "Year", "Q", "Petrol", "Diesel", "Battery electric", "Total"], col0=1)
    for i, row in enumerate(fleet):
        for j, x in enumerate(row):
            c = s_df.cell(6 + i, 1 + j, x)
            if j >= 3:
                c.fill = FILL_DATA
    df_last = 5 + len(fleet)
    DF = {c: f"Data_Fleet!${c}$6:${c}${df_last}" for c in "BDFG"}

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

    # ------------------------------------------------------------ Step_by_step: inputs sit inside the step that uses them
    # (user 2026-11-05: going back and forth between an Inputs tab and a Calculation tab was hard to follow)
    ws = s_calc
    title(ws, "Step by step: what goes in, and the sum",
          "Each step lists its inputs first, then the sums that use them. Yellow = an assumption you can change. "
          "Grey = a figure from a source (link on the right). White = worked out. Blue = a result to quote.")
    head(ws, 5, ["ID", "What", "Value", "Unit", "Where it comes from / how it is worked out", "Link"])
    I, C = {}, {}
    crow = [6]
    KEY_ROWS = []

    def csec(lab):
        put(ws, f"B{crow[0] + 1}", lab, F_H1)
        crow[0] += 2

    def sub(lab):
        put(ws, f"C{crow[0]}", lab, Font(name="Calibri", size=10, bold=True, italic=True, color=INK_2))
        crow[0] += 1

    def gap():
        crow[0] += 1

    def inp(iid, lab, val, unit, kind, src, where, link, note="", fmt=None):
        r = crow[0]
        put(ws, f"B{r}", iid, F_BOLD)
        put(ws, f"C{r}", lab, wrap=True)
        assume = kind == "Assumption"
        put(ws, f"D{r}", val, F_INPUT if assume else F_BODY, fmt, FILL_INPUT if assume else FILL_DATA, border=True)
        put(ws, f"E{r}", unit, F_NOTE)
        text = (f"{src}: {where}." if where else f"{src}.") + (f" {note}" if note else "")
        put(ws, f"F{r}", text, F_NOTE, wrap=True)
        if link:
            c = put(ws, f"G{r}", "link", F_LINK)
            c.hyperlink = link
        ws.row_dimensions[r].height = 15 * (1 + len(text) // 105)
        I[iid] = f"{SHEET}!$D${r}"
        crow[0] += 1

    def calc(cid, lab, fml, unit, how, fmt, key=False):
        r = crow[0]
        C[cid] = f"{SHEET}!$D${r}"
        put(ws, f"B{r}", cid, F_BOLD)
        put(ws, f"C{r}", lab, F_BOLD if key else F_BODY, wrap=True)
        put(ws, f"D{r}", fml, F_BOLD if key else F_BODY, fmt, FILL_KEY if key else None, border=True)
        put(ws, f"E{r}", unit, F_NOTE)
        put(ws, f"F{r}", how, F_NOTE, wrap=True)
        ws.row_dimensions[r].height = 15 * (1 + len(how) // 105)
        if key:
            KEY_ROWS.append(r)
        crow[0] += 1
        return C[cid]

    U_SUB = ("https://www.gov.uk/government/statistics/uk-road-transport-fuel-consumption-at-regional-and-local-"
             "authority-level-2005-to-2024")
    U_METH = ("https://assets.publishing.service.gov.uk/media/6a3ba0f5eaee00074150f312/subnational-road-transport-"
              "fuel-consumption-2024-methodology-report.pdf")
    U_DUKES = "https://www.gov.uk/government/statistics/dukes-calorific-values"
    U_TRA = "https://roadtraffic.dft.gov.uk/downloads"
    U_VEH = "https://www.gov.uk/government/statistical-data-sets/vehicle-licensing-statistics-data-tables"
    U_GHG = "https://www.gov.uk/government/collections/government-conversion-factors-for-company-reporting"
    U_ZAP = "https://www.zapmap.com/ev-stats/charging-price-index"
    U_VAN = "https://www.gov.uk/government/statistics/van-statistics-2019-to-2020"
    U_PR = "https://www.gov.uk/government/statistics/weekly-road-fuel-prices"
    U_QEP = "https://www.gov.uk/government/statistical-data-sets/gas-and-electricity-prices-in-the-non-domestic-sector"
    # Electricity sheet: rows 7-11 = quarters, C = key, D = published?, S = price and T = real change (selected band)
    ELK, ELP, ELC = "Electricity!$C$7:$C$11", "Electricity!$S$7:$S$11", "Electricity!$T$7:$T$11"

    csec("The period")
    inp("W1", "First week of the oil shock (a Monday)", START, "date", "Assumption", "T&E choice", "", "",
        "The first DESNZ price week after the US/Israeli strikes on Iran.", FMT_DATE)
    inp("W2", "Last week counted (a Monday)", end, "date", "Assumption", "T&E choice", "", "",
        f"The last complete week at build time (to {end + dt.timedelta(days=6):%d %b %Y}). Any Monday up to DESNZ's "
        f"latest (w/c {latest_week:%d %b %Y}) works.", FMT_DATE)

    csec("Step 1. How far do London's vans drive on diesel? (2026 is an ESTIMATE: DESNZ's latest year is 2024)")
    sub("What goes in")
    inp("V1", "Diesel used by vans in London, 2024", f"=Data_Boroughs!D{db_tot}", "ktoe", "Source data",
        "DESNZ, Sub-national road transport fuel consumption 2005-2024",
        "sheet 2024, 'Diesel LGV total', added up over the 33 boroughs (Data_Boroughs tab)", U_SUB,
        "ktoe = thousand tonnes of oil equivalent, an energy unit; step 2 turns it into litres.", "0.0")
    inp("V7", "Van traffic in London, 2024", tr[2024] / 1e9, "bn miles", "Source data",
        "DfT road traffic statistics", "London, light goods vehicles, 2024", U_TRA, "", "0.000")
    inp("V8", "Van traffic in London, 2025", tr[2025] / 1e9, "bn miles", "Source data",
        "DfT road traffic statistics", "London, light goods vehicles, 2025", U_TRA, "", "0.000")
    inp("V9", "Van traffic growth, 2026 vs 2025", 0.0, "%", "Assumption", "T&E assumption", "", "",
        "No 2026 traffic data yet, so held at the 2025 level.", FMT_PCT)
    inp("V10", "Share of van miles driven by electric vans, 2024", 0.0294, "%", "Source data",
        "DESNZ sub-national methodology note 2024", "Table 1", U_METH, "", "0.0%")
    inp("V11", "Electric vans as a share of all UK vans on the road, 2024", f"=AVERAGEIFS({DF['F']},{DF['B']},2024)/"
        f"AVERAGEIFS({DF['G']},{DF['B']},2024)", "%", "Source data", "DfT/DVLA licensing table VEH1103a",
        "average of the four quarters of 2024 (Data_Fleet tab)", U_VEH, "Used only to grow V10 to 2026.", "0.0%")
    inp("V12", "Electric vans as a share of all UK vans on the road, 2026", f"=AVERAGEIFS({DF['F']},{DF['B']},2026)/"
        f"AVERAGEIFS({DF['G']},{DF['B']},2026)", "%", "Source data", "DfT/DVLA licensing table VEH1103a",
        "average of Jan-Jun 2026 (Data_Fleet tab)", U_VEH, "", "0.0%")
    inp("V13", "Petrol vans as a share of all UK vans, 2024", f"=AVERAGEIFS({DF['D']},{DF['B']},2024)/"
        f"AVERAGEIFS({DF['G']},{DF['B']},2024)", "%", "Source data", "DfT/DVLA licensing table VEH1103a",
        "average of 2024", U_VEH, "", "0.0%")
    inp("V14", "Petrol vans as a share of all UK vans, 2026", f"=AVERAGEIFS({DF['D']},{DF['B']},2026)/"
        f"AVERAGEIFS({DF['G']},{DF['B']},2026)", "%", "Source data", "DfT/DVLA licensing table VEH1103a",
        "average of Jan-Jun 2026", U_VEH, "", "0.0%")
    inp("K1", "Kilometres in a mile", 1.609344, "km", "Source data", "Definition", "", "", "", "0.000")
    sub("The sum")
    calc("C1", "London van km, 2024", f"={I['V7']}*{I['K1']}", "bn km", "V7 x K1.", "0.000")
    calc("C2", "Share of those km driven on diesel, 2024", f"=1-{I['V10']}-{I['V13']}", "%",
         "Everything that isn't electric (V10) or petrol (V13).", "0.0%")
    calc("C3", "Diesel van km, 2024", f"={C['C1']}*{C['C2']}", "bn km", "C1 x C2.", "0.000")
    calc("C4", "London van km, 2026", f"={I['V8']}*(1+{I['V9']})*{I['K1']}", "bn km",
         "2025 traffic (V8) x (1 + V9) x K1.", "0.000")
    calc("C5", "Share of van km driven electric, 2026", f"={I['V10']}*{I['V12']}/{I['V11']}", "%",
         "The 2024 share (V10), grown as fast as the UK electric van fleet (V12 / V11).", "0.0%")
    calc("C6", "Share of van km driven on diesel, 2026", f"=1-{C['C5']}-{I['V14']}", "%", "1 - C5 - petrol (V14).",
         "0.0%")
    calc("C7", "Diesel van km, 2026", f"={C['C4']}*{C['C6']}", "bn km", "C4 x C6.", "0.000", key=True)
    calc("C8", "Diesel used by London's vans, 2026", f"={I['V1']}*{C['C7']}/{C['C3']}", "ktoe",
         "2024 diesel (V1), scaled by how much diesel driving changed (C7 / C3).", FMT_M)

    csec("Step 2. Turn that into litres")
    sub("What goes in")
    inp("V2", "Energy in one tonne of oil equivalent", 41.868, "GJ", "Source data", "DESNZ, DUKES Annex A",
        "conversion factors", U_DUKES, "", "0.000")
    inp("V3", "Energy in one tonne of diesel", dukes["gcv"], "GJ", "Source data", "DESNZ, DUKES Annex A.1",
        "row 'White diesel', 2025 (latest year, used for 2026)", U_DUKES, "Gross value, DUKES' standard basis.", "0.000")
    inp("V5", "Litres in one tonne of diesel", dukes["lpt"], "litres", "Source data", "DESNZ, DUKES Annex A.3",
        "row 'White diesel', 2025", U_DUKES, "", "0")
    inp("V6", "How far DESNZ's local estimates run above diesel actually sold", 0.069, "%", "Source data",
        "DESNZ sub-national methodology note 2024", "page 5", U_METH,
        "Nationally the local model comes out 6.9% too high, so we scale it down.", FMT_PCT)
    sub("The sum")
    calc("C9", "Diesel in thousand tonnes", f"={C['C8']}*{I['V2']}/{I['V3']}", "thousand t",
         "C8 x V2 / V3 (energy -> tonnes).", FMT_M)
    calc("C10", "Diesel in litres, as DESNZ's model gives it", f"={C['C9']}*{I['V5']}/1000", "m litres",
         "C9 x V5 (tonnes -> litres).", FMT_M)
    calc("C11", "Diesel London's vans use a year, 2026", f"={C['C10']}/(1+{I['V6']})", "m litres a year",
         "C10 / (1 + V6).", FMT_M, key=True)
    calc("C12", "Diesel used per week", f"={C['C11']}/365*7", "m litres a week",
         "C11 / 365 x 7 (spread evenly through the year).", "0.000")
    calc("C13", "Diesel van km per week", f"={C['C7']}*1000/365*7", "m km a week", "C7 x 1,000 / 365 x 7.", "0.00")
    sub("Only for the what-if tests (Sensitivity tab)")
    inp("V4", "Energy in one tonne of diesel, 'net' value", dukes["ncv"], "GJ", "Source data", "DESNZ, DUKES Annex A.2",
        "row 'White diesel', 2025", U_DUKES, "", "0.000")
    inp("V15", "Average diesel van fuel use", "=0.25716/2.58354*100", "L per 100km", "Source data",
        "DESNZ greenhouse gas conversion factors 2026",
        "diesel van average: 0.25716 kg CO2e per km / 2.58354 kg CO2e per litre", U_GHG, "", "0.00")

    csec("Step 3. If those vans were electric, how much electricity would they need?")
    sub("What goes in")
    inp("E1", "Electricity an electric van uses", 0.32519, "kWh per km", "Source data",
        "DESNZ greenhouse gas conversion factors 2026", "battery-electric van, average (up to 3.5t)", U_GHG, "", "0.000")
    inp("E2", "Extra for charging losses, cold, stop-start", 0.0, "%", "Assumption", "T&E assumption", "", "",
        "0% here; +15% is tested on the Sensitivity tab.", FMT_PCT)
    sub("The sum")
    calc("C14", "Electricity for the same km, a year", f"={C['C7']}*1000*{I['E1']}*(1+{I['E2']})", "m kWh a year",
         "C7 (bn km) x 1,000 x E1 x (1 + E2).", "#,##0")
    calc("C15", "Electricity per week", f"={C['C14']}/365*7", "m kWh a week", "C14 / 365 x 7.", "0.00")

    csec("Step 4. How much did prices change? (the week-by-week prices are on the Weekly and Electricity tabs)")
    sub("What goes in")
    inp("P1", "Diesel pump prices: latest week in the data", f"=MAX({DD_D})", "date", "Source data",
        "DESNZ weekly road fuel prices", "UK average diesel pump price every Monday (Data_Diesel tab)", U_PR,
        "VAT is taken off (businesses reclaim it); fuel duty stays in.", FMT_DATE)
    inp("P2", "Inflation (CPI): latest month in the data", f"=INDEX({CPI_M},COUNT({CPI_V}))", "month", "Source data",
        "ONS consumer prices index D7BT", "monthly (Data_CPI tab)",
        "https://www.ons.gov.uk/economy/inflationandpriceindices/timeseries/d7bt/mm23",
        "Last year's prices are raised by inflation so only the real rise counts. All £ are in this month's money.",
        "mmm yyyy")
    inp("P3", "Business electricity prices: latest quarter in the data", f"=MAX({DE_K})", "yyyyq", "Source data",
        "DESNZ quarterly energy prices, Table 3.4.2", "non-domestic electricity incl. Climate Change Levy, excl. VAT "
        "(Data_Elec tab)", U_QEP, "Jul-Dec 2026 not published yet (due 17 Dec 2026): we carry the Apr-Jun change forward.", "0")
    inp("E3", "Electricity tariff size band", "Small", "band", "Assumption", "T&E assumption", "", "",
        "Small = 20-499 MWh a year: a depot charging a handful to a few dozen vans.")
    inp("E4", "Share of charging done at public rapid chargers", 0.0, "%", "Assumption", "T&E assumption", "", "",
        "0% = all at the depot on a business tariff. 50% and 100% are tested on the Sensitivity tab.", FMT_PCT)
    inp("E5", "Public rapid charging price, Sep 2026 (incl. VAT)", 79, "p per kWh", "Source data",
        "Zapmap Charging Price Index", "50kW+ pay as you go, Sep 2026", U_ZAP, "", "0")
    inp("E6", "Public rapid charging price rise vs a year earlier", 0.04, "%", "Source data",
        "Zapmap Charging Price Index", "'up about 4% since Sep 2025'", U_ZAP, "", FMT_PCT)
    inp("E7", "VAT rate", 0.20, "%", "Source data", "HMRC", "standard rate", "", "", FMT_PCT)
    sub("The sum")
    calc("C16", "Money of which month? (all £ are in this month's prices)", f"={I['P2']}", "month", "= P2.", "mmm yyyy")
    calc("C17", "Inflation index in that month", f"=INDEX({CPI_V},COUNT({CPI_V}))", "index",
         "Months ONS hasn't published yet are held at this level.", "0.0")
    calc("C18", "Inflation over the latest 12 months", f"={C['C17']}/INDEX({CPI_V},COUNT({CPI_V})-12)", "ratio",
         "Used for months not yet published.", "0.0000")
    calc("C19", "Public rapid charging: price rise, excl. VAT", f"=({I['E5']}-{I['E5']}/(1+{I['E6']}))/(1+{I['E7']})",
         "p per kWh", "(E5 - E5 / (1 + E6)) / (1 + E7).", FMT_P)
    sub("Only for the what-if 'pre-shock' baseline (Sensitivity tab)")
    inp("W3", "Weeks before the shock to average", 4, "weeks", "Assumption", "T&E choice", "", "",
        "The headline compares with the same week a year earlier instead.", "0")
    calc("C20", "Diesel price just before the shock, excl. VAT", f"=AVERAGEIFS({DD_P},{DD_D},\">=\"&({I['W1']}-7*{I['W3']}),"
         f"{DD_D},\"<\"&{I['W1']})", "p per litre", "Average of the W3 weeks before W1.", FMT_P)
    calc("C21", "Inflation index in the month of those weeks",
         f"=IFERROR(INDEX({CPI_V},MATCH(DATE(YEAR({I['W1']}-7),MONTH({I['W1']}-7),1),{CPI_M},0)),{C['C17']})", "index",
         "February 2026 for a 2 March start.", "0.0")
    qk = f"(YEAR({I['W1']})*10+ROUNDUP(MONTH({I['W1']})/3,0))"
    calc("C22", "Quarter before the shock", f"=IF(MOD({qk},10)=1,{qk}-7,{qk}-1)", "yyyyq", "20254 = Oct-Dec 2025.", "0")
    calc("C23", "Electricity price in that quarter, chosen band", f"=INDEX({ELP},MATCH({C['C22']},{ELK},0))", "p per kWh",
         "Electricity tab.", FMT_P)
    calc("C24", "Inflation index, middle month of that quarter",
         f"=IFERROR(INDEX({CPI_V},MATCH(DATE(INT({C['C22']}/10),MOD({C['C22']},10)*3-1,1),{CPI_M},0)),{C['C17']})",
         "index", "", "0.0")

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

    csec("Step 5. Add up every week from W1 to W2 (one row per week on the Weekly tab)")
    sub("The sum")
    calc("C25", "Weeks counted", f"=COUNTIF({WIN},1)", "weeks", "W1 to W2.", "0")
    calc("C26", "Diesel London's vans bought in those weeks", f"={S('N')}", "m litres", "C12 x weeks.", FMT_M)
    calc("C27", "Average rise in the diesel price vs the same week a year earlier", f"=AVERAGEIFS({WC('L')},{WIN},1)",
         "p per litre", "Excl. VAT, after inflation.", "0.0")
    calc("C28", "Extra spent on diesel, all London vans", f"={S('O')}", "£m",
         "Each week: litres x price rise. Added up.", FMT_GBPM, key=True)
    calc("C29", "Average change in business electricity price vs a year earlier", f"=AVERAGEIFS({WC('R')},{WIN},1)",
         "p per kWh", "After inflation. Negative = cheaper.", FMT_P)
    calc("C30", "Extra spent on electricity if those vans had been electric", f"={S('T')}", "£m",
         "Each week: kWh x price change. Added up. Negative = they'd have paid less.", FMT_GBPM)
    calc("C31", "Avoided by going electric, all London vans", f"={C['C28']}-{C['C30']}", "£m", "C28 - C30.",
         FMT_GBPM, key=True)
    calc("C32", "of which rests on the estimated Jul-Dec electricity price",
         f"=SUMIFS({WC('T')},{WIN},1,{WC('V')},TRUE)", "£m", "Part of C30.", FMT_GBPM)

    csec("Step 6. How much of that is London's businesses?")
    sub("What goes in")
    inp("B1", "Miles a year driven by business-kept vans in London", vans["bus"], "bn miles", "Source data",
        "DfT Van Survey 2019-20", "table VAN0411, London, business-kept", U_VAN,
        "Vans kept by a company, partnership or sole trader (report p5).", "0.000")
    inp("B2", "Miles a year driven by privately kept vans in London", vans["priv"], "bn miles", "Source data",
        "DfT Van Survey 2019-20", "table VAN0411, London, privately kept", U_VAN,
        "Vans kept by individuals. 'Unknown' keepership is left out, as DfT does.", "0.000")
    inp("B3", "Miles a year by an average London business van", vans["bus_avg"], "miles", "Source data",
        "DfT Van Survey 2019-20", "table VAN0411, London, business-kept average", U_VAN, "", "#,##0")
    sub("The sum")
    calc("C33", "Business share of London van miles", f"={I['B1']}/({I['B1']}+{I['B2']})", "%", "B1 / (B1 + B2).",
         FMT_PCT)
    calc("C34", "Extra spent on diesel, business-kept vans", f"={C['C28']}*{C['C33']}", "£m", "C28 x C33.", FMT_GBPM,
         key=True)
    calc("C35", "HEADLINE: avoided by London's businesses had their vans been electric", f"={C['C31']}*{C['C33']}", "£m",
         "C31 x C33.", FMT_GBPM, key=True)
    calc("C36", "Per business van", f"={C['C31']}/{C['C13']}*{I['B3']}*{I['K1']}*7/365", "£ per van",
         "Saving per km driven (C31 over all diesel km in the period) x the km a business van drives in the period "
         "(B3 x K1, for the same number of weeks).", "£#,##0", key=True)
    calc("C37", "Per day, business-kept vans", f"={C['C35']}/({C['C25']}*7)", "£m a day", "C35 / days.",
         "£0.00\"m\"")
    calc("C38", "Range, changing one assumption at a time", "=Sensitivity!F20", "£m", "Sensitivity tab.", None, key=True)
    calc("C39", "Low case, all the cautious assumptions together", "=Sensitivity!F18", "£m", "Sensitivity tab.", FMT_GBPM)
    sub("Wider definition: every van mainly used for work, including vans kept by individuals (added 6 Nov 2026)")
    inp("B4", "Privately kept London vans: share of their miles that are work driving", f"={VU_PRIV}", "%", "Source data",
        "DfT Van Survey 2019-20", "London shares by main use (VAN0404) x GB average miles by main use (VAN0211); "
        "Data_VanUse tab", U_VAN, "Vans kept by individuals but mainly used for work (sole traders are already in B1). "
        "T&E estimate (London x GB mix).",
        FMT_PCT)
    inp("B5", "Business-kept London vans: share of their miles that are work driving", f"={VU_BUS}", "%", "Source data",
        "DfT Van Survey 2019-20", "same tables, Data_VanUse tab", U_VAN, "", FMT_PCT)
    calc("C40", "Work driving as a share of all London van miles", f"=({I['B1']}*{I['B5']}+{I['B2']}*{I['B4']})/"
         f"({I['B1']}+{I['B2']})", "%", "(B1 x B5 + B2 x B4) / (B1 + B2).", FMT_PCT)
    calc("C41", "Avoided by every van mainly used for work", f"={C['C31']}*{C['C40']}", "£m",
         "C31 x C40. Alternative to the C35 headline, not added to it.", FMT_GBPM, key=True)

    dv = DataValidation(type="list", formula1='"' + ",".join(BANDS) + '"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(I["E3"].split("!")[1].replace("$", ""))
    ws.freeze_panes = "D6"

    # ------------------------------------------------------------ Electricity
    put(s_el, "B2", "Electricity: price change per quarter (DESNZ QEP 3.4.2, depot tariff)", F_TITLE)
    put(s_el, "B3", "Real change = this quarter's price - the same quarter a year earlier x CPI ratio (middle month of the "
        "quarter, year on year). Quarters DESNZ hasn't published (next QEP 17 Dec 2026) take the latest published real "
        "change: ESTIMATE, shaded.", F_SUB)
    labs =["Quarter", "Key", "Published?", "CPI month (mid-quarter)", "CPI ratio y-o-y"]
    for _b in BANDS:
        labs += ["Price, p/kWh", "Same qtr a year earlier", "Real change, p/kWh"]
    labs += ["Price, p/kWh", "Real change, p/kWh"]
    head(s_el, 6, labs, col0=2, height=44)
    qrows = [(2025, 4), (2026, 1), (2026, 2), (2026, 3), (2026, 4)]
    for i, (y, q) in enumerate(qrows):
        r = 7 + i
        put(s_el, f"B{r}", f"{y} Q{q}")
        put(s_el, f"C{r}", y * 10 + q, fmt="0")
        put(s_el, f"D{r}", f"=ISNUMBER(MATCH(C{r},{DE_K},0))")
        put(s_el, f"E{r}", f"=DATE(INT(C{r}/10),MOD(C{r},10)*3-1,1)", fmt="mmm yyyy")
        put(s_el, f"F{r}", f"=IFERROR(INDEX({CPI_V},MATCH(E{r},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(E{r},-12),{CPI_M},0)),"
            f"{C['C18']})", fmt="0.0000")
        for j, b in enumerate(BANDS):
            cp, cb, cc = L(7 + 3 * j), L(8 + 3 * j), L(9 + 3 * j)
            put(s_el, f"{cb}{r}", f"=INDEX({DE_B[b]},MATCH(C{r}-10,{DE_K},0))", fmt=FMT_P)
            put(s_el, f"{cp}{r}", f"=IF(D{r},INDEX({DE_B[b]},MATCH(C{r},{DE_K},0)),{cb}{r}*F{r}+{cc}$14)", fmt=FMT_P)
            put(s_el, f"{cc}{r}", f"=IF(D{r},{cp}{r}-{cb}{r}*F{r},{cc}$14)", F_BOLD, FMT_P)
        put(s_el, f"S{r}", f"=INDEX($G{r}:$R{r},MATCH({I['E3']},$G$5:$R$5,0))", fmt=FMT_P)
        put(s_el, f"T{r}", f"=INDEX($G{r}:$R{r},MATCH({I['E3']},$G$5:$R$5,0)+2)", F_BOLD, FMT_P)
    # band names sit above the price column of each group (G, J, M, P) for the MATCH
    for j, b in enumerate(BANDS):
        put(s_el, f"{L(7 + 3 * j)}5", b, F_BOLD)
    put(s_el, "S5", "Selected band (Step_by_step E3)", F_BOLD)
    put(s_el, "B13", "Latest published quarter", F_BOLD)
    put(s_el, "C13", f"=MAX({DE_K})", F_BOLD, "0")
    put(s_el, "B14", "Its real change (used for unpublished quarters)", F_BOLD)
    for j in range(4):
        cc = L(9 + 3 * j)
        put(s_el, f"{cc}14", f"=INDEX({DE_B[BANDS[j]]},MATCH($C$13,{DE_K},0))-INDEX({DE_B[BANDS[j]]},MATCH($C$13-10,{DE_K},0))*"
            f"IFERROR(INDEX({CPI_V},MATCH(DATE(INT($C$13/10),MOD($C$13,10)*3-1,1),{CPI_M},0))/INDEX({CPI_V},"
            f"MATCH(EDATE(DATE(INT($C$13/10),MOD($C$13,10)*3-1,1),-12),{CPI_M},0)),{C['C18']})", F_BOLD, FMT_P)
    # shade the quarters DESNZ hasn't published (estimates)
    s_el.conditional_formatting.add("B7:T11", FormulaRule(formula=["$D7=FALSE"], fill=FILL_WARN))
    put(s_el, "B16", "Shaded rows = not yet published by DESNZ: ESTIMATE (latest published real change carried forward).",
        F_NOTE)

    # ------------------------------------------------------------ Weekly
    put(s_wk, "A2", "Weekly calculation (one row per DESNZ price week, Jan 2026 on)", F_TITLE)
    put(s_wk, "A3", "Column B = 1 for weeks inside the window (Step_by_step W1-W2); Step_by_step step 5 sums those rows. "
        "£m are in reference-month prices (Step_by_step C16) unless the column says otherwise.", F_SUB)
    put(s_wk, "A5", "Headline: year-on-year", F_H1)
    put(s_wk, "W5", "Alternative baseline: rise since just before the shock", F_H1)
    put(s_wk, "AE5", "For the Sensitivity sheet", F_H1)
    cols = [
        ("A", "Week (Monday)", FMT_DATE), ("B", "In window (1/0)", "0"), ("C", "Diesel pump, p/L", FMT_P),
        ("D", "VAT %", "0"), ("E", "Diesel ex-VAT, p/L", FMT_P), ("F", "Same week a year earlier", FMT_DATE),
        ("G", "Diesel ex-VAT then, p/L", FMT_P), ("H", "Month", "mmm yyyy"), ("I", "CPI (latest if not yet published)", "0.0"),
        ("J", "CPI ratio vs a year earlier", "0.0000"), ("K", "Year-earlier price in this week's money, p/L", FMT_P),
        ("L", "Diesel rise, real, p/L", FMT_P), ("M", "Uprate to reference month", "0.0000"),
        ("N", "Diesel used this week, m L", "0.000"), ("O", "Extra diesel spend, £m", "0.000"), ("P", "Quarter key", "0"),
        ("Q", "Electricity real change, selected band, p/kWh", FMT_P), ("R", "Electricity change used (depot/public mix), p/kWh", FMT_P),
        ("S", "Electricity if electric, m kWh", "0.000"), ("T", "Extra electricity cost, £m", "0.000"),
        ("U", "Net saving had vans been electric, £m", "0.000"), ("V", "Electricity price estimated?", None),
        ("W", "Pre-shock diesel in this week's money, p/L", FMT_P), ("X", "Diesel rise vs pre-shock, p/L", FMT_P),
        ("Y", "Extra diesel vs pre-shock, £m", "0.000"), ("Z", "Electricity price this quarter, selected band, p/kWh", FMT_P),
        ("AA", "Electricity rise vs pre-shock quarter, p/kWh", FMT_P), ("AB", "Extra electricity vs pre-shock, £m", "0.000"),
        ("AC", "Net saving vs pre-shock, £m", "0.000"), ("AD", "Net saving, money of the day, £m", "0.000"),
        ("AE", "Extra electricity, depot Very Small band, £m", "0.000"),
        ("AF", "Extra electricity, depot Small/Medium band, £m", "0.000"),
        ("AG", "Extra electricity, all public rapid, £m", "0.000"),
        ("AH", "Extra electricity, depot selected band, £m", "0.000"),
    ]
    for i, (col, lab, _f) in enumerate(cols):
        c = s_wk.cell(6, i + 1, lab)
        c.font, c.fill, c.border = F_HDR, FILL_HDR, BOX
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    s_wk.row_dimensions[6].height = 80
    s_wk.freeze_panes = "C7"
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
            "I": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0)),{C['C17']})",
            "J": f"=IFERROR(INDEX({CPI_V},MATCH(H{r},{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(H{r},-12),{CPI_M},0)),{C['C18']})",
            "K": f"=G{r}*J{r}",
            "L": f"=E{r}-K{r}",
            "M": f"={C['C17']}/I{r}",
            "N": f"={C['C12']}",
            "O": f"=N{r}*L{r}/100*M{r}",
            "P": f"=YEAR(A{r})*10+ROUNDUP(MONTH(A{r})/3,0)",
            "Q": f"=INDEX({ELC},MATCH(P{r},{ELK},0))",
            "R": f"=(1-{I['E4']})*Q{r}+{I['E4']}*{C['C19']}",
            "S": f"={C['C15']}",
            "T": f"=S{r}*R{r}/100*M{r}",
            "U": f"=O{r}-T{r}",
            "V": f"=NOT(INDEX(Electricity!$D$7:$D$11,MATCH(P{r},{ELK},0)))",
            "W": f"={C['C20']}*I{r}/{C['C21']}",
            "X": f"=E{r}-W{r}",
            "Y": f"=N{r}*X{r}/100*M{r}",
            "Z": f"=INDEX({ELP},MATCH(P{r},{ELK},0))",
            "AA": f"=Z{r}-{C['C23']}*I{r}/{C['C24']}",
            "AB": f"=S{r}*((1-{I['E4']})*AA{r}+{I['E4']}*{C['C19']})/100*M{r}",
            "AC": f"=Y{r}-AB{r}",
            "AD": f"=U{r}/M{r}",
            "AE": f"=S{r}*INDEX(Electricity!$I$7:$I$11,MATCH(P{r},{ELK},0))/100*M{r}",
            "AF": f"=S{r}*INDEX(Electricity!$O$7:$O$11,MATCH(P{r},{ELK},0))/100*M{r}",
            "AG": f"=S{r}*{C['C19']}/100*M{r}",
            "AH": f"=S{r}*Q{r}/100*M{r}",
        }
        for j, (col, _lab, fmt) in enumerate(cols):
            c = s_wk.cell(r, j + 1, f[col])
            if fmt:
                c.number_format = fmt
        d += dt.timedelta(days=7)

    # ------------------------------------------------------------ Sensitivity
    title(s_sens, "Sensitivity: net saving had London's vans been electric",
          "Each row changes ONE assumption from the central case (rows 8-17), except the low and high cases. £m, reference-month prices.")
    head(s_sens, 6, ["#", "Case", "All London vans", "vs central", "Business-kept vans"])
    c28, c30 = C["C28"], C["C30"]
    sens = [
        ("S1", "Central: year on year, volumes scaled to DUKES, depot Small band", f"={C['C31']}"),
        ("S2", "Pre-shock baseline (rise since the W3 weeks / the quarter before the shock)", f"={S('AC')}"),
        ("S3", "Volumes as DESNZ publishes them (no scaling to DUKES, +6.9%)", f"={c28}*(1+{I['V6']})-{c30}"),
        ("S4", "Net calorific value for ktoe -> litres (+6.4%)", f"={c28}*{I['V3']}/{I['V4']}-{c30}"),
        ("S5", "Volumes from mileage instead: diesel van-km x V15 L/100km",
         f"={c28}*({C['C7']}*{I['V15']}*10/{C['C11']})-{c30}"),
        ("S6", "Depot tariff: Very Small band (0-20 MWh a year)", f"={c28}-{S('AE')}"),
        ("S7", "Depot tariff: Small/Medium band (500-1,999 MWh a year)", f"={c28}-{S('AF')}"),
        ("S8", "Half the charging at public rapid chargers", f"={c28}-(0.5*{S('AH')}+0.5*{S('AG')})"),
        ("S9", "All charging at public rapid chargers", f"={c28}-{S('AG')}"),
        ("S10", "Electric van uses 15% more electricity", f"={c28}-1.15*{c30}"),
        ("S11", "Money of the day (not uprated to reference-month prices)", f"={S('AD')}"),
        ("LOW", "LOW CASE: lower of the two baselines + all public charging + 15% more electricity",
         f"=MIN({c28},{S('Y')})-1.15*{S('AG')}"),
        ("HIGH", "HIGH CASE: volumes as published + net calorific value", f"={c28}*(1+{I['V6']})*{I['V3']}/{I['V4']}-{c30}"),
    ]
    SENS = {}
    for i, (sid, lab, fml) in enumerate(sens):
        r = 7 + i
        SENS[sid] = r
        bold = sid in ("S1", "LOW", "HIGH")
        put(s_sens, f"B{r}", sid, F_BOLD)
        put(s_sens, f"C{r}", lab, F_BOLD if bold else F_BODY)
        put(s_sens, f"D{r}", fml, fmt=FMT_GBPM, border=True)
        put(s_sens, f"E{r}", f"=D{r}/$D$7-1", fmt="+0%;-0%;0%", border=True)
        put(s_sens, f"F{r}", f"=D{r}*{C['C33']}", F_BOLD, FMT_GBPM, FILL_KEY if bold else None, border=True)
    assert SENS["LOW"] == 18
    put(s_sens, "C20", "Range across the one-at-a-time rows (S1-S11)", F_BOLD)
    for c in "DF":
        put(s_sens, f"{c}20", f'=TEXT(MIN({c}7:{c}17),"£#,##0")&"m to "&TEXT(MAX({c}7:{c}17),"£#,##0")&"m"', F_BOLD,
            border=True, align="right")
    put(s_sens, "C22", "Rows S6-S9 assume the central tariff settings (Step_by_step E3 = Small, E4 = 0%). Public charging "
        "prices are Zapmap spot readings, not a full series. S3-S5 change diesel volumes only.", F_NOTE, wrap=True)
    s_sens.merge_cells("C22:F23")

    # ------------------------------------------------------------ Read_me
    put(s_read, "B2", "London's vans and the 2026 oil shock", F_TITLE)
    put(s_read, "B3", f"How much extra London's diesel vans have paid for fuel since the oil shock began, and how much "
        f"they would have saved had they been electric. Built {TODAY:%d %b %Y} with DESNZ prices to w/c "
        f"{latest_week:%d %b %Y} and ONS CPI to {ref_month:%b %Y}.", F_SUB, wrap=True)
    s_read.row_dimensions[3].height = 28
    put(s_read, "B5", "Headline", F_H1)
    # wording (2026-11-03): "avoided ... extra fuel costs from the shock", not "saved on fuel" (that reads as the whole bill)
    put(s_read, "B6", f'="If London\'s businesses had run electric vans, charged on a business electricity tariff, they would '
        f'have avoided about £"&TEXT({C["C35"]},"#,##0")&"m of the extra fuel costs from the oil shock ("&TEXT({I["W1"]},"d mmmm")&'
        f'" to "&TEXT({I["W2"]}+6,"d mmmm yyyy")&"): about £"&TEXT({C["C36"]},"#,##0")&" per van."', F_KPI, wrap=True)
    s_read.row_dimensions[6].height = 66
    put(s_read, "B7", f'="London\'s business-kept diesel vans paid £"&TEXT({C["C34"]},"#,##0")&"m more for diesel than in the '
        f'same weeks a year earlier (all London vans: £"&TEXT({C["C28"]},"#,##0")&"m). Business electricity was "&'
        f'IF({C["C30"]}<0,"slightly cheaper","dearer")&" in real terms than a year earlier. Range £"&'
        f'TEXT(MIN(Sensitivity!F7:F17),"#,##0")&"m-£"&TEXT(MAX(Sensitivity!F7:F17),"#,##0")&"m; all cautious assumptions '
        f'together £"&TEXT(Sensitivity!F18,"#,##0")&"m. Counting every van mainly used for work, including vans kept by '
        f'individuals ("&TEXT({C["C40"]},"0%")&" of London van miles): about £"&TEXT({C["C41"]},"#,##0")&"m. £ in "&'
        f'TEXT({C["C16"]},"mmmm yyyy")&" prices, excluding VAT."',
        F_BODY, wrap=True)
    s_read.row_dimensions[7].height = 44
    rm = [
        ("How to read this workbook", None),
        ("Short_version: the four steps on one page.", 1),
        ("Step_by_step: the full method in six steps. Each step lists what goes in (with source and link) and then the "
         "sums that use it, so you never need to switch tabs. Yellow cells are assumptions you can change; grey cells "
         "come from a source; blue cells are the results to quote.", 1),
        ("Electricity: the depot electricity price change per quarter. Weekly: one row per week, prices and £. "
         "Sensitivity: the range. Checks: the workbook against an independent Python re-calculation.", 1),
        ("Sources: every source with its link and publication date. Data_ tabs: the raw tables (diesel prices, CPI, "
         "electricity prices, van fleet, borough fuel use).", 1),
        ("Method in one paragraph", None),
        ("DESNZ's local-authority fuel model gives the diesel London's vans used in 2024; we convert it to litres, scale it to "
         "diesel actually sold, and roll it forward to 2026 with DfT van traffic and the growing electric share. Each week, "
         "the extra diesel spend = litres that week x (this week's ex-VAT pump price - the same week a year earlier, uprated "
         "by CPI). The electric comparison drives the same kilometres on electricity at a business (depot) tariff and "
         "applies that tariff's real change over the year. Net saving = extra diesel spend - extra electricity cost. "
         "'London's businesses' = the share of London van mileage driven by vans kept by companies, partnerships and sole traders (75%).", 1),
        ("Assumptions (all on Step_by_step, yellow cells)", None),
        ("1. Price-only: this year's litres x the price change. Energy only: no charger, vehicle or maintenance costs.", 1),
        ("2. Baseline = the same week a year earlier, in real terms (T&E's EU diesel briefing method). "
         "Pre-shock baseline is a sensitivity.", 1),
        ("3. Prices exclude VAT (businesses reclaim it) and include fuel duty (52.95p all year) and, for electricity, the "
         "Climate Change Levy.", 1),
        ("4. Volumes are spread evenly over the year (no seasonal pattern). 2026 van traffic = 2025.", 1),
        ("5. Electric vans: 0.325 kWh/km (DESNZ), charged at the depot on a Small-band business tariff.", 1),
        ("6. A London pump premium or fleet-card discount cancels out, because only the change in price counts.", 1),
        ("What is an estimate, not data", None),
        ("2026 diesel volumes: rolled forward from DESNZ's 2024 figures (2025 data due ~June 2027).", 1),
        ("Electricity prices for Jul-Dec 2026: DESNZ publishes Q3 on 17 Dec 2026; until then the latest real change "
         "(Q2 2026) is carried forward (Step_by_step C32 shows how much this matters).", 1),
        ("CPI for months ONS hasn't published yet (Oct 2026 on) is held at the latest month.", 1),
        ("How to quote it", None),
        ("Say 'about £Xm since March' and 'London's businesses' or 'business-kept vans', 'charged on a business tariff'. "
         "Say the 2026 volumes are estimated. Don't add it to the HMRC-based UK diesel premium (different method), and "
         "don't mix it with Dataforce figures.", 1),
        ("Updating", None),
        ("New DESNZ weekly prices or ONS CPI: save the new file in data/london_vans/ and run "
         "scripts/build_london_vans_simple.py --check. Or paste new rows into Data_Diesel / Data_CPI and move W2 on Step_by_step.", 1),
    ]
    r = 9
    for text, kind in rm:
        if kind is None and r > 9:
            r += 1
        put(s_read, f"B{r}", text, F_H1 if kind is None else F_BODY, wrap=kind is not None)
        if kind:
            s_read.row_dimensions[r].height = 15 * (1 + len(text) // 140)
        r += 1

    # ------------------------------------------------------------ Short_version (user 2026-11-03: the rest is hard to follow)
    ws = s_short
    put(ws, "B2", "London's vans and the oil shock: the short version", F_TITLE)
    put(ws, "B3", "The whole analysis in four steps. Every number is live: it comes from the Step_by_step tab.", F_SUB)
    period = f'TEXT({I["W1"]},"d mmm")&" to "&TEXT({I["W2"]}+6,"d mmm yyyy")'
    steps = [
        ("1", "How much diesel did London's vans buy?", [
            (f'="Diesel bought, "&{period}', f"={C['C26']}", "m litres", FMT_M, False,
             "Step_by_step C26 (DESNZ London fuel data, rolled forward to 2026)"),
        ]),
        ("2", "How much more did each litre cost than a year earlier?", [
            ("Average rise, after inflation, excluding VAT", f"={C['C27']}", "p a litre", "0.0", False,
             "Step_by_step C27 (DESNZ weekly pump prices)"),
            ("Extra spent on diesel  (litres x rise)", f"={C['C28']}", "£m", FMT_GBPM, True,
             "Worked out week by week, so it is close to, not exactly, step 1 x step 2"),
        ]),
        ("3", "What if those vans had been electric?", [
            ("Electricity needed to drive the same distance", f"={C['C15']}*{C['C25']}", "m kWh", "#,##0", False,
             "Step_by_step C15 x weeks"),
            ("Change in business electricity price vs a year earlier", f"={C['C29']}", "p a kWh", "0.0", False,
             "Step_by_step C29 (DESNZ business electricity prices; negative = cheaper)"),
            ("Extra spent on electricity  (kWh x change)", f"={C['C30']}", "£m", FMT_GBPM, False,
             "Negative = electric vans would have paid LESS than a year earlier"),
            ("Avoided by going electric, all London vans  (diesel extra - electricity extra)", f"={C['C31']}", "£m",
             FMT_GBPM, True, "Step_by_step C31"),
        ]),
        ("4", "How much of that is London's businesses?", [
            ("Share of London van mileage driven by business-kept vans", f"={C['C33']}", "", "0%", False,
             "DfT Van Survey"),
            ("Avoided by London's businesses  (all vans x share)", f"={C['C35']}", "£m", FMT_GBPM, True,
             "THE HEADLINE (Step_by_step C35)"),
            ("Per business van", f"={C['C36']}", "£", "£#,##0", True, "Step_by_step C36"),
            ("Wider: share of London van miles that are work driving, incl. individuals' vans", f"={C['C40']}", "", "0%",
             False, "DfT Van Survey, main use of each van (Step_by_step C40, Data_VanUse tab)"),
            ("Avoided by every van used for work  (all vans x share)", f"={C['C41']}", "£m", FMT_GBPM, True,
             "Step_by_step C41: an alternative to the headline, not on top of it"),
        ]),
    ]
    r = 5
    for num, q, lines in steps:
        put(ws, f"B{r}", num, F_KPI, align="center")
        put(ws, f"C{r}", q, F_H1)
        ws.row_dimensions[r].height = 24
        r += 1
        for lab, fml, unit, fmt, bold, where in lines:
            put(ws, f"C{r}", lab, F_BOLD if bold else F_BODY)
            put(ws, f"D{r}", fml, F_BOLD if bold else F_BODY, fmt, FILL_KEY if bold else None, border=True)
            put(ws, f"E{r}", unit, F_NOTE)
            put(ws, f"F{r}", where, F_NOTE)
            r += 1
        r += 1
    put(ws, f"C{r}", "The line to use", F_H1)
    put(ws, f"C{r + 1}", "=Read_me!B6", F_BOLD, wrap=True)
    ws.merge_cells(f"C{r + 1}:F{r + 1}")
    ws.row_dimensions[r + 1].height = 34
    r += 3
    put(ws, f"C{r}", "What the rest of the workbook does (you don't need it to explain the result, only to defend it)", F_H1)
    rest = [
        "Weekly: prices change every week, so steps 1-3 are done one week at a time and added up.",
        "Inflation: last year's prices are uprated with CPI, so the rise is a real one; £ are in "
        "the latest CPI month's prices.",
        "Volumes: DESNZ's latest London figure is for 2024; it is rolled forward to 2026 with van traffic (an estimate).",
        "Electricity for Jul-Dec 2026 is estimated until DESNZ publishes on 17 Dec 2026.",
        '="- Sensitivity: if every van charged at public rapid chargers, it falls to £"&TEXT(Sensitivity!F15,"#,##0")&'
        '"m; with all the cautious assumptions together, £"&TEXT(Sensitivity!F18,"#,##0")&"m."',
        "Step_by_step and Sources: where every number comes from, with links.",
    ]
    for i, t in enumerate(rest):
        put(ws, f"C{r + 1 + i}", t if t.startswith("=") else "- " + t, F_BODY)
        ws.merge_cells(f"C{r + 1 + i}:F{r + 1 + i}")

    # ------------------------------------------------------------ Sources
    title(s_src, "Sources", "Local copies are in data/london_vans/. Accessed = when T&E downloaded the file.")
    head(s_src, 5, ["#", "Source", "What we use from it", "Published", "Link", "Local file"])
    srcs = [
        ("DESNZ, Sub-national road transport fuel consumption statistics, 2005-2024", "Diesel LGV fuel use by London borough, 2024 (V1)",
         "30 Jun 2026", U_SUB, "subnational-road-transport-fuel-consumption-tables-2005-2024.xlsx"),
        ("DESNZ, Sub-national road transport fuel consumption: methodology summary 2024", "6.9% above DUKES (V6); electric share 2.94% (V10)",
         "30 Jun 2026", U_METH, "subnational-road-transport-fuel-consumption-2024-methodology-report.pdf"),
        ("DESNZ, DUKES Annex A.1-A.3: calorific values and density of fuels", "White diesel CV and litres per tonne (V3-V5)",
         "Jul 2026", U_DUKES, "DUKES_A.1-A.3.xlsx"),
        ("DfT, Road traffic statistics: region traffic by vehicle type", "London LGV vehicle-miles 2024-25 (V7, V8)",
         "2026", U_TRA, "region_traffic_by_vehicle_type.csv"),
        ("DfT, VEH1103a: licensed vehicles by body type and fuel type", "UK van fleet by fuel (V11-V14, Data_Fleet)",
         "23 Sep 2026", U_VEH, "veh1103.ods"),
        ("DESNZ, Weekly road fuel prices (CSV, 2018 onwards)", "Diesel pump price, duty, VAT each Monday (Data_Diesel)",
         f"{latest_week + dt.timedelta(days=1):%d %b %Y}", "https://www.gov.uk/government/statistics/weekly-road-fuel-prices",
         os.path.basename(F_PRICES)),
        ("ONS, CPI index 00: all items, 2015=100 (D7BT)", "Inflation, to put prices in real terms (Data_CPI)",
         "Oct 2026 (Sep figure)", "https://www.ons.gov.uk/economy/inflationandpriceindices/timeseries/d7bt/mm23",
         os.path.basename(F_CPI)),
        ("DESNZ, QEP Table 3.4.2: non-domestic fuel prices incl. CCL", "Business electricity price by size band (Data_Elec)",
         "29 Sep 2026", "https://www.gov.uk/government/statistical-data-sets/gas-and-electricity-prices-in-the-non-domestic-sector",
         "table_341.xlsx"),
        ("DfT, Van statistics 2019-20 (Van Survey), VAN0411", "Business-kept share of London van miles; miles per van (B1-B3)",
         "2021", U_VAN, "van-statistics-2019-to-2020.ods"),
        ("DESNZ, Greenhouse gas reporting: conversion factors 2026", "Electric van kWh/km (E1); diesel van L/100km (V15)",
         "Jun 2026", U_GHG, "data/diesel_premium/ghg-conversion-factors-2026-flat-format-revised.xlsx"),
        ("Zapmap, Charging Price Index", "Public rapid charging price and its change (E5, E6)", "Oct 2026 (Sep figure)",
         U_ZAP, ""),
    ]
    for i, (name, use, pub, url, fn) in enumerate(srcs):
        r = 6 + i
        put(s_src, f"B{r}", i + 1)
        put(s_src, f"C{r}", name, wrap=True)
        put(s_src, f"D{r}", use, F_NOTE, wrap=True)
        put(s_src, f"E{r}", pub, F_NOTE)
        c = put(s_src, f"F{r}", url, F_LINK, wrap=True)
        c.hyperlink = url
        put(s_src, f"G{r}", fn, F_NOTE, wrap=True)
        s_src.row_dimensions[r].height = 30

    # ------------------------------------------------------------ Checks
    py = derive(prices, cpi, boroughs, dukes, tr, fleet, qep, vans, end)
    title(s_ck, "Checks", "Workbook formulas against an independent Python re-calculation (scripts/build_london_vans_simple.py).")
    head(s_ck, 5, ["Check", "Workbook", "Python", "Difference", "OK?"])
    CK = [
        ("London 2024 ktoe: borough sum = DESNZ's Inner + Outer totals", f"=Data_Boroughs!D{db_tot}", desnz_lon_2024, 1e-6),
        ("V1 London diesel LGV 2024, ktoe", I["V1"], py["ktoe"], 1e-6),
        ("C8 London van diesel 2026, ktoe", C["C8"], py["ktoe26"], 1e-6),
        ("C7 diesel van-km 2026, bn", C["C7"], py["dkm26"], 1e-9),
        ("C11 litres 2026, m", C["C11"], py["lit26"], 1e-6),
        ("C14 kWh 2026, m", C["C14"], py["kwh26"], 1e-6),
        ("C17 CPI reference", C["C17"], py["cpi_ref"], 1e-9),
        ("C19 public rapid rise, p/kWh", C["C19"], py["pub_rise"], 1e-9),
        ("C20 pre-shock diesel, p/L", C["C20"], py["pre_price"], 1e-9),
        ("C25 weeks in window", C["C25"], py["weeks"], 1e-9),
        ("C26 litres in window, m", C["C26"], py["lit_win"], 1e-6),
        ("C27 average diesel rise, p/L", C["C27"], py["dd_avg"], 1e-6),
        ("C28 extra diesel spend, £m", C["C28"], py["prem_d"], 1e-6),
        ("C29 average electricity change, p/kWh", C["C29"], py["de_avg"], 1e-6),
        ("C30 extra electricity, £m", C["C30"], py["prem_e"], 1e-6),
        ("C31 net saving all vans, £m", C["C31"], py["net"], 1e-6),
        ("C32 electricity on estimated quarters, £m", C["C32"], py["e_est"], 1e-6),
        ("C33 business share", C["C33"], py["biz"], 1e-9),
        ("C35 HEADLINE business-kept, £m", C["C35"], py["headline"], 1e-6),
        ("C36 per van, £", C["C36"], py["per_van"], 1e-4),
        ("B4 privately kept vans: work share of miles", I["B4"], py["w_priv"], 1e-9),
        ("B5 business-kept vans: work share of miles", I["B5"], py["w_bus"], 1e-9),
        ("C40 work share of all London van miles", C["C40"], py["work"], 1e-9),
        ("C41 avoided by vans used for work, £m", C["C41"], py["work_saving"], 1e-6),
        *[(f"Sensitivity {k}, all vans £m", f"=Sensitivity!D{SENS[k]}", py[k], 1e-6) for k in SENS],
        ("Every week in the window has a DESNZ price (no gaps)", f"=COUNTIFS({DD_D},\">=\"&{I['W1']},{DD_D},\"<=\"&{I['W2']})",
         py["weeks"], 1e-9),
    ]
    for i, (lab, ref, val, tol) in enumerate(CK):
        r = 6 + i
        put(s_ck, f"B{r}", lab)
        put(s_ck, f"C{r}", ref if ref.startswith("=") else f"={ref}", fmt="0.0000")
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
          f"QEP to {qep[-1][0]} Q{qep[-1][1]}; {len(CK)} checks")
    print(f"Python: headline £{py['headline']:.1f}m, all vans £{py['net']:.1f}m, extra diesel £{py['prem_d']:.1f}m, "
          f"elec £{py['prem_e']:.1f}m, per van £{py['per_van']:.0f}, low £{py['LOW'] * py['biz']:.1f}m")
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
        print("Excel recalculated:", ck[f"F{n_last + 2}"].value, bad or "")
        print(v["Read_me"]["B6"].value)
        print(v["Read_me"]["B7"].value)
        assert not bad
