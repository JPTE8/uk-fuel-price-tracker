"""Build fuel_prices/petrol_premium/UK_Petrol_Premium.xlsx: the petrol twin of fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx.

    uv run --with openpyxl --with pywin32 python scripts/build_petrol_premium.py [--end YYYY-MM-DD] [--check]

Same layout, tab names and formula style as the diesel workbook (the user's original sheet), with
petrol as the headline:
  Calc_Economy     petrol premium since 2 Mar 2026: extra spent on petrol vs the same weeks of 2025,
                   excluding duty and VAT, 2025 in 2026 prices; estimated part; per person / day / week /
                   second; weekly table and chart (measured vs estimated volumes)
  Calc_PerVehicle  a 50-litre petrol fill; the average petrol car over the window, and the same driving
                   in a BEV charged at home (the diesel workbook's eVan comparison, for a car)
  Params           the one window control (C8), car and BEV parameters, Ofgem cap, DUKES road share,
                   population
  Prices_Weekly    DESNZ weekly unleaded pump price, duty, VAT (petrol only)
  CPI, Volumes     ONS CPI; HMRC unleaded petrol clearances, with T&E's gap-fill for missing months
  Notes            method and sources

Inputs come from the fuel price tracker's fetched files (data/fuel_price_tracker/) and the fixed files
in data/diesel_premium/; nothing is typed by hand except the stated parameters. Every result is a live
formula. --check recalculates in a separate hidden Excel (never the user's open one) and refuses to
write the file unless the headline equals the tracker's compute() to 1e-9. pandas is not used.
STANDALONE: DESNZ / HMRC / DUKES / ONS / Ofgem / DESNZ GHG only; never Dataforce or New AutoMotive.
"""
import datetime as dt
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_fuel_price_tracker as B  # noqa: E402  loaders, constants and compute() (for the check)

sys.stdout.reconfigure(encoding="utf-8")
ROOT = B.ROOT
OUT = ROOT / "fuel_prices/petrol_premium/UK_Petrol_Premium.xlsx"
FIRST = dt.date(2024, 1, 1)

# ---- styles copied from UK_Diesel_Premium.xlsx
INK, GREY, TEAL, NOTE = "1A1A19", "52514E", "0B4F6C", "8A8983"
F_T = Font(name="Calibri", size=20, bold=True, color=INK)
F_H = Font(name="Calibri", size=13, bold=True, color=INK)
F_B = Font(name="Calibri", size=10, color=INK)
F_BB = Font(name="Calibri", size=10, bold=True, color=INK)
F_IN = Font(name="Calibri", size=10, bold=True, color="0000CC")
F_N = Font(name="Calibri", size=9, color=NOTE)
F_LAB = Font(name="Calibri", size=9, bold=True, color=GREY)
F_BIG = Font(name="Calibri", size=22, bold=True, color=TEAL)
F_HD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FILL_IN = PatternFill("solid", fgColor="FFF7D6")
FILL_HD = PatternFill("solid", fgColor=TEAL)
FILL_EST = PatternFill("solid", fgColor="FFEB9C")
WRAP = Alignment(wrap_text=True, vertical="top")
DATE = "dd mmm yyyy"


def put(ws, addr, value, font=F_B, fmt=None, fill=None, wrap=False):
    c = ws[addr]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = WRAP
    return c


def head(ws, row, col0, names):
    for j, n in enumerate(names):
        c = ws.cell(row, col0 + j, n)
        c.font, c.fill = F_HD, FILL_HD
        c.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 30


def build(path, end):
    prices = B.load_prices()
    cpi, cpi_rel = B.load_cpi()
    hmrc_path, hmrc = B.load_hmrc()
    dukes = B.load_dukes()
    per_km, per_litre = B.load_ghg()
    bev = B.load_bev_kwh()
    if end >= B.START + dt.timedelta(days=364):
        sys.exit("STOP: from w/c 1 Mar 2027 the baseline would be a crisis week; this workbook has no two-year rule")
    weeks_all = sorted(d for d in prices if FIRST <= d <= max(prices))
    win = [B.START + dt.timedelta(days=7 * i) for i in range((end - B.START).days // 7 + 1)]
    m_last = B.month_of(end + dt.timedelta(days=6))
    months = []
    m = FIRST
    while m <= m_last:
        months.append(m)
        m = B.month_add(m, 1)
    cpi_months = sorted(m for m in cpi if m >= FIRST)
    caps = [c for c in B.OFGEM_CAPS]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ce = wb.create_sheet("Calc_Economy")
    pv = wb.create_sheet("Calc_PerVehicle")
    pa = wb.create_sheet("Params")
    pw = wb.create_sheet("Prices_Weekly")
    cp = wb.create_sheet("CPI")
    vo = wb.create_sheet("Volumes")
    no = wb.create_sheet("Notes")
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False

    # ------------------------------------------------------------ Prices_Weekly (petrol)
    put(pw, "A1", "DESNZ weekly road fuel prices, UK, unleaded petrol (ULSP), pence/litre. Date = the Monday the prices "
                  "were collected, applied to the week starting that Monday. Columns E-F are formulas.", F_N)
    head(pw, 2, 1, ["Week commencing", "ULSP pump", "ULSP duty", "ULSP VAT %", "ULSP ex-tax", "ULSP ex-VAT"])
    for i, d in enumerate(weeks_all):
        r = 3 + i
        p, du, v = prices[d]["petrol"]
        pw.cell(r, 1, d).number_format = DATE
        for j, x in enumerate((p, du, v)):
            pw.cell(r, 2 + j, x)
        pw.cell(r, 5, f"=B{r}/(1+D{r}/100)-C{r}").number_format = "0.00"
        pw.cell(r, 6, f"=B{r}/(1+D{r}/100)").number_format = "0.00"
    PW_L = 2 + len(weeks_all)
    PWA, PWB, PWE = f"Prices_Weekly!$A$3:$A${PW_L}", f"Prices_Weekly!$B$3:$B${PW_L}", f"Prices_Weekly!$E$3:$E${PW_L}"
    for c_, w in zip("ABCDEF", (16, 11, 11, 11, 11, 11)):
        pw.column_dimensions[c_].width = w
    pw.freeze_panes = "A3"

    # ------------------------------------------------------------ CPI
    put(cp, "A1", f"ONS CPI index D7BT (all items, 2015=100), MM23. Release {cpi_rel}.", F_N)
    head(cp, 2, 1, ["Month", "CPI index"])
    for i, mth in enumerate(cpi_months):
        cp.cell(3 + i, 1, mth).number_format = "mmm yyyy"
        cp.cell(3 + i, 2, cpi[mth])
    CP_L = 2 + len(cpi_months)
    CPA, CPB = f"CPI!$A$3:$A${CP_L}", f"CPI!$B$3:$B${CP_L}"
    put(cp, "D3", "Latest month", F_BB)
    put(cp, "E3", f"=MAX(A3:A{CP_L})", F_B, "mmm yyyy")
    put(cp, "D4", "Latest 12-month ratio (used where the 2026 month is not out yet)", F_BB)
    put(cp, "E4", f"=INDEX({CPB},MATCH(E3,{CPA},0))/INDEX({CPB},MATCH(EDATE(E3,-12),{CPA},0))", F_B, "0.0000")
    cp.column_dimensions["A"].width, cp.column_dimensions["D"].width = 12, 52

    # ------------------------------------------------------------ Params
    put(pa, "B2", "Parameters", F_T)
    put(pa, "B3", "Blue-on-yellow cells are inputs. Everything else in the workbook is a live formula off these and the "
                  "source sheets.", F_B)
    put(pa, "B6", "Window", F_H)
    put(pa, "B7", "Crisis window start (week commencing)")
    put(pa, "C7", B.START, F_IN, DATE, FILL_IN)
    put(pa, "E7", "T&E: 2 Mar 2026, the first Monday after the strikes on Iran. Baseline = same week, 364 days earlier.", F_N)
    put(pa, "B8", "Crisis window end (week commencing, last week included)")
    put(pa, "C8", end, F_IN, DATE, FILL_IN)
    put(pa, "E8", "THE single window control (drop-down of available weeks). Fully measured volumes only: pick 22 Jun 2026.", F_N)
    put(pa, "B9", "Per-fill price week (= window end, C8)")
    put(pa, "C9", "=Params!$C$8", F_B, DATE)
    put(pa, "E9", "The per-fill figures use the last week of the window, so they move with the window control.", F_N)
    put(pa, "B10", "Tank size for the per-fill figure")
    put(pa, "C10", 50, F_IN, "0", FILL_IN)
    put(pa, "D10", "litres", F_N)
    put(pa, "E10", "T&E: 50 L", F_N)
    put(pa, "B12", "Average UK petrol car", F_H)
    put(pa, "B13", "Annual distance")
    put(pa, "C13", B.CAR_KM, F_IN, "#,##0", FILL_IN)
    put(pa, "D13", "km/yr", F_N)
    put(pa, "E13", "T&E's EU assumption (A continent squeezed), as the diesel workbook's T&E column. About 6,200 miles.", F_N)
    put(pa, "B14", "Petrol car, average")
    put(pa, "C14", per_km[("Cars (by size)", "Average car", "petrol")], F_IN, "0.00000", FILL_IN)
    put(pa, "D14", "kg CO2e/km", F_N)
    put(pa, "E14", "DESNZ GHG conversion factors 2026 (flat file revised 31 Jul 2026): Passenger vehicles > Cars (by size) > "
                   "Average car > Petrol.", F_N)
    put(pa, "B15", "Petrol (average biofuel blend)")
    put(pa, "C15", per_litre["petrol"], F_IN, "0.00000", FILL_IN)
    put(pa, "D15", "kg CO2e/litre", F_N)
    put(pa, "E15", "DESNZ GHG conversion factors 2026: Fuels > Liquid fuels > Petrol (average biofuel blend).", F_N)
    put(pa, "B16", "Petrol car fuel use")
    put(pa, "C16", "=Params!$C$14/Params!$C$15*100", F_B, "0.00")
    put(pa, "D16", "L/100km", F_N)
    put(pa, "E16", "Derived = per-km factor / per-litre factor (about 36 UK mpg).", F_N)
    put(pa, "B17", "Battery-electric car, average")
    put(pa, "C17", bev, F_IN, "0.00000", FILL_IN)
    put(pa, "D17", "kWh/km", F_N)
    put(pa, "E17", "DESNZ GHG conversion factors 2026: SECR kWh UK electricity for EVs > Cars (by size) > Average car > BEV.", F_N)
    put(pa, "B19", "Electricity for the BEV (home charging)", F_H)
    put(pa, "B20", "Ofgem price cap, GB average electricity unit rate, Direct Debit, as households pay it (5% VAT to Sep 2026; "
                   "no VAT 1 Oct 2026 - 31 Mar 2027). Kept as paid: a household pays VAT on both petrol and electricity. Standing "
                   "charge left out (it is paid whether or not a car is charged).", F_N, wrap=True)
    pa.merge_cells("B20:E20")
    pa.row_dimensions[20].height = 36
    head(pa, 21, 2, ["Cap period starts", "p/kWh as paid", "VAT included", "Source"])
    for i, (s, rate, vat, url) in enumerate(caps):
        r = 22 + i
        put(pa, f"B{r}", dt.date.fromisoformat(s), F_B, DATE)
        put(pa, f"C{r}", rate, F_IN, "0.00", FILL_IN)
        put(pa, f"D{r}", vat / 100, F_IN, "0%", FILL_IN)
        put(pa, f"E{r}", url.replace("https://www.", ""), F_N)
    CAP_L = 21 + len(caps)
    CAPS, CAPR = f"Params!$B$22:$B${CAP_L}", f"Params!$C$22:$C${CAP_L}"
    rc = CAP_L + 2
    put(pa, f"B{rc}", "Custom home tariff (optional)")
    pa[f"C{rc}"].fill = FILL_IN
    pa[f"C{rc}"].font = F_IN
    put(pa, f"D{rc}", "p/kWh as paid", F_N)
    put(pa, f"E{rc}", "Leave blank to use the Ofgem cap. Enter an overnight tariff here to replace it for every week.", F_N)
    CUSTOM = f"Params!$C${rc}"
    rr = rc + 2
    put(pa, f"B{rr}", "Share of HMRC volumes that is road fuel", F_H)
    put(pa, f"B{rr + 1}", f"DESNZ DUKES 2026 Table 3.2, {dukes['year']}, thousand tonnes. All petrol is road fuel.", F_N)
    put(pa, f"B{rr + 2}", "Petrol, road transport")
    put(pa, f"C{rr + 2}", dukes["p_road"], F_IN, "#,##0.0", FILL_IN)
    put(pa, f"D{rr + 2}", "kt", F_N)
    put(pa, f"B{rr + 3}", "Petrol, total demand")
    put(pa, f"C{rr + 3}", dukes["p_total"], F_IN, "#,##0.0", FILL_IN)
    put(pa, f"D{rr + 3}", "kt", F_N)
    put(pa, f"B{rr + 4}", "Road share of petrol")
    put(pa, f"C{rr + 4}", f"=Params!$C${rr + 2}/Params!$C${rr + 3}", F_B, "0.0%")
    SHARE = f"Params!$C${rr + 4}"
    rp = rr + 6
    put(pa, f"B{rp}", "UK population", F_H)
    put(pa, f"B{rp + 1}", "People, mid-2025")
    put(pa, f"C{rp + 1}", B.POPULATION["value"], F_IN, "#,##0", FILL_IN)
    put(pa, f"E{rp + 1}", B.POPULATION["source"] + " (provisional, released 27 Nov 2025).", F_N)
    POP = f"Params!$C${rp + 1}"
    for c_, w in zip("ABCDE", (3, 46, 14, 14, 90)):
        pa.column_dimensions[c_].width = w

    # ------------------------------------------------------------ Volumes (petrol)
    put(vo, "A1", f"HMRC Hydrocarbon Oils Bulletin ({hmrc_path.name}), Table 2c: duty-paid clearances by calendar month, million "
                  "litres, UK. Fossil 'Unleaded petrol' column only.", F_N)
    head(vo, 2, 1, ["Month", "HMRC petrol (ML)", "Status", "Petrol, all uses (ML)", "Petrol, road (ML)"])
    war = [mth for mth in months if mth in hmrc and mth >= B.month_of(B.START)]
    row_of = {}
    for i, mth in enumerate(months):
        r = 3 + i
        row_of[mth] = r
        vo.cell(r, 1, mth).number_format = "mmm yyyy"
        if mth in hmrc:
            vo.cell(r, 2, hmrc[mth]["petrol"]).number_format = "#,##0.0"
            vo.cell(r, 4, f"=B{r}")
        else:
            vo.cell(r, 4, f"=D{r - 12}*$H$10")
            for c_ in range(1, 6):
                vo.cell(r, c_).fill = FILL_EST
        vo.cell(r, 3, f'=IF(B{r}<>"","Measured","Estimated")')
        vo.cell(r, 5, f"=D{r}*{SHARE}")
        vo.cell(r, 4).number_format = vo.cell(r, 5).number_format = "#,##0.0"
    VO_L = 2 + len(months)
    w0, w1 = row_of[war[0]], row_of[war[-1]]
    put(vo, "G9", f"Gap-fill ratio, petrol: {war[0]:%b}-{war[-1]:%b %Y} vs same months a year earlier", F_BB)
    put(vo, "H10", f"=SUM(B{w0}:B{w1})/SUM(B{w0 - 12}:B{w1 - 12})", F_B, "0.0000")
    put(vo, "G10", "Ratio", F_B)
    put(vo, "G3", "Estimated months (shaded) are T&E ESTIMATES, not data: the month's 2025 volume x the average year-on-year "
                  "change over the war months HMRC has published (H10). T&E's own method, as in the diesel workbook.", F_N, wrap=True)
    vo.merge_cells("G3:L6")
    VOA, VOC, VOE = f"Volumes!$A$3:$A${VO_L}", f"Volumes!$C$3:$C${VO_L}", f"Volumes!$E$3:$E${VO_L}"
    for c_, w in zip("ABCDEFG", (12, 16, 11, 18, 16, 3, 16)):
        vo.column_dimensions[c_].width = w

    # ------------------------------------------------------------ Calc_Economy
    n0, n1 = 30, 29 + len(win)
    put(ce, "B2", "UK petrol premium since the strikes on Iran", F_T)
    put(ce, "B3", "Petrol spending in the crisis window minus spending in the same weeks of 2025, prices excluding duty and "
                  "VAT, 2025 inflated to 2026 prices with CPI. T&E method, UK sources. The petrol twin of UK_Diesel_Premium.xlsx.")
    put(ce, "B4", "Economy-wide cost: taxes treated as neutral, as T&E did. Drivers' own costs (with duty and VAT) are on Calc_PerVehicle.")
    put(ce, "B6", "Window", F_H)
    put(ce, "B7", f'=TEXT(Params!$C$7,"d mmm")&" - "&TEXT(Params!$C$8+6,"d mmm yyyy")&" ("&SUM($D${n0}:$D${n1})&" weeks) vs same weeks of 2025"')
    put(ce, "R6", f'="Weekly petrol premium, £m (2026 prices), "&TEXT(Params!$C$7,"d mmm")&" - "&TEXT(Params!$C$8+6,"d mmm yyyy")')
    for col_, lab, fml, fmt in (("B", "Petrol premium, total", f"=SUM($N${n0}:$N${n1})", '"£"#,##0.0"m"'),
                                ("E", "Per day", f"=B10/(SUM($D${n0}:$D${n1})*7)", '"£"#,##0.0"m/day"'),
                                ("H", "Per person in the UK", f"=B10*1000000/{POP}", '"£"#,##0.00'),
                                ("K", "On measured volumes only", "=E16", '"£"#,##0.0"m"')):
        put(ce, f"{col_}9", lab, F_LAB)
        put(ce, f"{col_}10", fml, F_BIG, fmt)
    put(ce, "B13", "How much of the petrol figure rests on estimated volumes", F_H)
    put(ce, "B14", "Weeks with estimated volumes")
    put(ce, "E14", f'=COUNTIFS($D${n0}:$D${n1},1,$F${n0}:$F${n1},"Estimated")', F_BB, "0")
    put(ce, "B15", "Petrol premium in those weeks")
    put(ce, "E15", f'=SUMIFS($N${n0}:$N${n1},$D${n0}:$D${n1},1,$F${n0}:$F${n1},"Estimated")', F_BB, '"£"#,##0.0"m"')
    put(ce, "F15", "=IF(B10=0,0,E15/B10)", F_BB, "0.0%")
    put(ce, "G15", "of the total")
    put(ce, "B16", "Petrol premium on measured volumes only")
    put(ce, "E16", "=B10-E15", F_BB, '"£"#,##0.0"m"')
    put(ce, "B17", f"Estimated weeks use HMRC volumes that don't exist yet (latest month in the file: {max(hmrc):%B %Y}). They are "
                   "T&E estimates, not data; don't quote the total as fully measured.", F_N)
    put(ce, "B19", "The petrol premium in other units (averages of the total, so they carry the same estimate)", F_H)
    head(ce, 20, 2, ["Unit", "", "", "Value"])
    for i, (lab, fml, fmt) in enumerate((("A week", "=E10*7", '"£"#,##0.0"m"'), ("A day", "=E10", '"£"#,##0.0"m"'),
                                         ("A second", "=E10*1000000/86400", '"£"#,##0'),
                                         ("Per person in the UK, measured volumes only", f"=E16*1000000/{POP}", '"£"#,##0.00'))):
        put(ce, f"B{21 + i}", lab)
        put(ce, f"E{21 + i}", fml, F_BB, fmt)
    head(ce, 29, 2, ["Week commencing", "Week ends", "In window", "Baseline week", "Volumes", "CPI ratio 26/25", "Petrol ML 2026",
                     "Petrol ML 2025", "Petrol ex-tax p/L 2026", "Petrol ex-tax p/L 2025", "Petrol spend £m 2026",
                     "Petrol spend £m 2025 (2026 prices)", "Petrol premium £m", "Measured volumes", "Estimated volumes (T&E estimate)",
                     "Chart label"])

    def vol(col_ref):  # road ML in the 7 days from the date in col_ref, split across months (as the diesel workbook)
        d = col_ref
        return (f"(MIN(7,EOMONTH({d},0)-{d}+1)*INDEX({VOE},MATCH(DATE(YEAR({d}),MONTH({d}),1),{VOA},0))/DAY(EOMONTH({d},0))"
                f"+(7-MIN(7,EOMONTH({d},0)-{d}+1))*INDEX({VOE},MATCH(DATE(YEAR({d}+6),MONTH({d}+6),1),{VOA},0))/DAY(EOMONTH({d}+6,0)))")
    for i, w in enumerate(win):
        r = n0 + i
        ce.cell(r, 2, w).number_format = "d mmm yy"
        f = {
            "C": f"=$B{r}+6", "D": f"=IF(AND($B{r}>=Params!$C$7,$B{r}<=Params!$C$8),1,0)", "E": f"=$B{r}-364",
            "F": (f'=IF(OR(INDEX({VOC},MATCH(DATE(YEAR($B{r}),MONTH($B{r}),1),{VOA},0))="Estimated",'
                  f'INDEX({VOC},MATCH(DATE(YEAR($B{r}+6),MONTH($B{r}+6),1),{VOA},0))="Estimated"),"Estimated","Measured")'),
            "G": (f"=IFERROR(INDEX({CPB},MATCH(DATE(YEAR($B{r}),MONTH($B{r}),1),{CPA},0))/INDEX({CPB},MATCH(EDATE(DATE(YEAR($B{r}),"
                  f"MONTH($B{r}),1),-12),{CPA},0)),CPI!$E$4)"),
            "H": "=" + vol(f"$B{r}"), "I": "=" + vol(f"$E{r}"),
            "J": f"=INDEX({PWE},MATCH($B{r},{PWA},0))", "K": f"=INDEX({PWE},MATCH($E{r},{PWA},0))",
            "L": f"=H{r}*J{r}/100", "M": f"=I{r}*K{r}*$G{r}/100", "N": f"=IF($D{r}=1,L{r}-M{r},0)",
            "O": f'=IF(AND($D{r}=1,$F{r}="Measured"),$N{r},0)', "P": f'=IF(AND($D{r}=1,$F{r}="Estimated"),$N{r},0)',
            "Q": f'=TEXT($B{r},"d mmm")'}
        for c_, v in f.items():
            cell = ce[f"{c_}{r}"]
            cell.value = v
            cell.number_format = {"C": "d mmm yy", "E": "d mmm yy", "G": "0.0000", "D": "0"}.get(c_, "#,##0.0")
    for c_, w in zip("ABCDEFGHIJKLMNOPQ", (3, 13, 11, 8, 13, 11, 9, 11, 11, 10, 10, 11, 12, 11, 11, 13, 10)):
        ce.column_dimensions[c_].width = w
    ch = BarChart()
    ch.type, ch.grouping, ch.overlap = "col", "stacked", 100
    ch.title = "Weekly petrol premium, £m (2026 prices)"
    data = Reference(ce, min_col=15, max_col=16, min_row=29, max_row=n1)
    ch.add_data(data, titles_from_data=True)
    ch.set_categories(Reference(ce, min_col=17, min_row=n0, max_row=n1))
    ch.series[0].graphicalProperties.solidFill = "FF8754"   # T&E orange: measured
    ch.series[1].graphicalProperties.solidFill = "B4D8F4"   # T&E pale blue: estimated
    ch.y_axis.title = "£m"
    ch.y_axis.delete = False
    ch.x_axis.delete = False
    ch.legend.position = "b"
    ch.height, ch.width = 9, 22
    ce.add_chart(ch, "S6")

    # ------------------------------------------------------------ Calc_PerVehicle
    p0, p1 = 40, 39 + len(win)
    LW = "Params!$C$13*7/365*Params!$C$16/100"        # litres a week
    KW = "Params!$C$13*7/365*Params!$C$17"            # kWh a week
    put(pv, "B2", "What the petrol premium means per fill and per car", F_T)
    put(pv, "B3", "Driver's-eye figures use the price actually paid: petrol with duty and VAT, and home electricity as households "
                  "pay it.")
    put(pv, "B4", "Same window as Calc_Economy (Params C8). 2025 prices inflated to 2026 with CPI, except where a line says not.")
    put(pv, "B6", "Filling a 50-litre petrol tank", F_H)
    rows = [("Price week (window end)", "=Params!$C$9", DATE),
            ("ULSP pump price, that week (p/L)", f"=INDEX({PWB},MATCH(Params!$C$9,{PWA},0))", "0.00"),
            ("Same week of 2025", "=Params!$C$9-364", DATE),
            ("ULSP pump price then (p/L)", f"=INDEX({PWB},MATCH((Params!$C$9-364),{PWA},0))", "0.00"),
            ("CPI ratio 26/25", (f"=IFERROR(INDEX({CPB},MATCH(DATE(YEAR(Params!$C$9),MONTH(Params!$C$9),1),{CPA},0))/INDEX({CPB},"
                                  f"MATCH(EDATE(DATE(YEAR(Params!$C$9),MONTH(Params!$C$9),1),-12),{CPA},0)),CPI!$E$4)"), "0.0000"),
            ("2025 price in 2026 prices (p/L)", "=D10*D11", "0.00"),
            ("Extra cost of a full tank (2026 prices)", "=Params!$C$10*(D8-D12)/100", '"£"#,##0.00'),
            ("Extra cost of a full tank, as paid (not inflation-adjusted)", "=Params!$C$10*(D8-D10)/100", '"£"#,##0.00')]
    for i, (lab, fml, fmt) in enumerate(rows):
        r = 7 + i
        put(pv, f"B{r}", lab)
        put(pv, f"D{r}", fml, F_BIG if r in (13, 14) else F_B, fmt)
    put(pv, "B16", "Average UK petrol car over the window", F_H)
    rows = [("Distance in the window (km)", f"=SUM($C${p0}:$C${p1})*Params!$C$13*7/365", "#,##0"),
            ("Extra petrol cost vs same weeks of 2025 (incl. duty and VAT, 2026 prices)", f"=SUM($H${p0}:$H${p1})", '"£"#,##0.00'),
            ("  per week", f"=D18/SUM($C${p0}:$C${p1})", '"£"#,##0.00'),
            ("Petrol cost, crisis window", f"=SUM($I${p0}:$I${p1})", '"£"#,##0.00'),
            ("BEV home charging cost, same window", f"=SUM($J${p0}:$J${p1})", '"£"#,##0.00'),
            ("Saving from driving a BEV instead", "=D20-D21", '"£"#,##0.00'),
            ("Extra petrol cost, as paid (not inflation-adjusted)", f"=SUM($L${p0}:$L${p1})", '"£"#,##0.00')]
    for i, (lab, fml, fmt) in enumerate(rows):
        r = 17 + i
        put(pv, f"B{r}", lab)
        put(pv, f"D{r}", fml, F_BIG if r in (18, 22) else F_B, fmt)
    put(pv, "B25", "Car parameters (Params): 10,000 km a year (T&E's EU assumption); L/100km and kWh/km from the DESNZ 2026 GHG "
                   "conversion factors (average car). BEV charged at home at the Ofgem cap as paid; a cheaper overnight tariff "
                   "(Params custom tariff) would cost less, public rapid charging more.", F_N, wrap=True)
    pv.merge_cells("B25:M26")
    head(pv, 39, 2, ["Week commencing", "In window", "CPI ratio", "ULSP pump p/L 2026", "ULSP pump p/L 2025",
                     "Electricity p/kWh as paid", "Extra petrol cost £", "Petrol cost 2026 £", "BEV cost 2026 £",
                     "Extra p/L incl. tax (2026 prices)", "Extra petrol cost, not adjusted £"])
    for i in range(len(win)):
        r, rc_ = p0 + i, n0 + i
        f = {"B": f"=Calc_Economy!B{rc_}", "C": f"=Calc_Economy!D{rc_}", "D": f"=Calc_Economy!G{rc_}",
             "E": f"=INDEX({PWB},MATCH($B{r},{PWA},0))", "F": f"=INDEX({PWB},MATCH(($B{r}-364),{PWA},0))",
             "G": f"=IF(ISNUMBER({CUSTOM}),{CUSTOM},INDEX({CAPR},MATCH($B{r},{CAPS},1)))",
             "H": f"=$C{r}*{LW}*K{r}/100", "I": f"=$C{r}*{LW}*E{r}/100", "J": f"=$C{r}*{KW}*G{r}/100",
             "K": f"=E{r}-F{r}*D{r}", "L": f"=$C{r}*{LW}*(E{r}-F{r})/100"}
        for c_, v in f.items():
            cell = pv[f"{c_}{r}"]
            cell.value = v
            cell.number_format = {"B": "d mmm yy", "C": "0", "D": "0.0000"}.get(c_, "#,##0.00")
    for c_, w in zip("ABCDEFGHIJKLM", (3, 13, 9, 11, 11, 11, 11, 11, 11, 11, 11, 12, 3)):
        pv.column_dimensions[c_].width = w
    pv.column_dimensions["B"].width = 13

    # ------------------------------------------------------------ Notes
    put(no, "B2", "Method and sources", F_T)
    put(no, "B3", f"Petrol twin of UK_Diesel_Premium.xlsx (UK recreation of T&E, 'A continent squeezed', 23 Sep 2026). Built by "
                  f"scripts/build_petrol_premium.py on {dt.date.today():%d %b %Y}; window w/c 2 Mar - w/c {end:%d %b %Y}.", F_B)
    notes = [
        ("What the premium is", "Spending on petrol in each crisis week minus spending in the same week of 2025 (364 days earlier), "
         "prices excluding duty and VAT, 2025 spend inflated to 2026 prices with CPI. It is a year-on-year change in what road users "
         "paid for the fuel itself; if people buy less petrol, the figure goes down."),
        ("Prices", "DESNZ 'Weekly road fuel prices' (UK), ULSP pump price, duty and VAT per week. Ex-tax = pump / (1 + VAT) - duty. "
         "Each week uses its own duty, so a duty change is handled automatically."),
        ("Volumes", f"HMRC Hydrocarbon Oils Bulletin ({hmrc_path.name}), Table 2c, fossil unleaded petrol clearances (biofuels "
         "excluded, as T&E did). Monthly litres are spread evenly over each month's days."),
        ("Gap-fill (ESTIMATE)", "Months HMRC has not published: that month's 2025 volume x the average year-on-year change over the "
         "war months HMRC has published (Volumes H10). T&E's method; an estimate, not data."),
        ("Road share", f"DUKES 2026 Table 3.2 ({dukes['year']}): all petrol is road fuel (100%)."),
        ("Inflation", f"ONS CPI D7BT, same-month ratio 2026/2025. Where the 2026 month is not out yet, the latest 12-month ratio is "
         f"used. Release {cpi_rel}."),
        ("Window", "One control: Params C8 (drop-down). From w/c 1 Mar 2027 'the same week a year earlier' would be a crisis week; "
         "the build stops there until the user decides the baseline."),
        ("Per fill", "50 L x (ULSP pump price in the last week of the window - the same week of 2025), in 2026 prices and as paid."),
        ("Per car", "Average UK petrol car: 10,000 km a year and DESNZ 2026 average-car fuel use. Extra cost = litres a week x (this "
         "week's pump price - the same week of 2025 in 2026 prices), summed over the window. Pump prices only, so it rests on no "
         "estimated volumes. The same driving in a BEV charged at home on the Ofgem cap is set against it."),
        ("Per person", "The premium / the UK population (ONS mid-2025, provisional). An average across the population, not what each "
         "person paid."),
        ("Status", "Separate from UK_ZEV_Dashboard.xlsx (Dataforce) and from New AutoMotive; never mix. Built and checked against "
         "the T&E fuel price tracker, which it must equal to the penny (the build refuses otherwise)."),
    ]
    for i, (k, v) in enumerate(notes):
        r = 6 + i
        put(no, f"B{r}", k, F_BB, wrap=True)
        put(no, f"C{r}", v, F_B, wrap=True)
        no.row_dimensions[r].height = 15 * (len(v) // 120 + 1)
    no.column_dimensions["B"].width, no.column_dimensions["C"].width = 22, 130

    dv = DataValidation(type="list", formula1=f"=Calc_Economy!$B${n0}:$B${n1}", allow_blank=False)
    pa.add_data_validation(dv)
    dv.add("C8")
    wb.active = 0
    wb.save(path)
    return n0, n1


def recalc(path):
    import pythoncom
    import win32com.client as win32
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(str(path))
        xl.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=True)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()


def check(path, end):
    prices = B.load_prices()
    cpi, _ = B.load_cpi()
    _, hmrc = B.load_hmrc()
    res = B.compute(prices, hmrc, cpi, B.load_dukes(), B.load_ghg(), end)
    g = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ce, pv = g["Calc_Economy"], g["Calc_PerVehicle"]
    t = res["totals"]["petrol"]
    car = next(s for s in res["sizes"] if s["label"] == "Average petrol car")
    yago = end - dt.timedelta(days=364)
    pn, py = prices[end]["petrol"][0], prices[yago]["petrol"][0]
    m = B.month_of(end)
    ratio = cpi[m] / cpi[B.month_add(m, -12)] if m in cpi else cpi[max(cpi)] / cpi[B.month_add(max(cpi), -12)]
    l100 = car["l100"]
    lw = B.CAR_KM * 7 / 365 * l100 / 100
    kw = B.CAR_KM * 7 / 365 * B.load_bev_kwh()
    caps = sorted(B.OFGEM_CAPS)
    cap = lambda d: [c for c in caps if c[0] <= d.isoformat()][-1][1]  # noqa: E731
    wks = [dt.date.fromisoformat(w["week"]) for w in res["weeks"]]
    bev_cost = sum(kw * cap(w) / 100 for w in wks)
    pet_cost = sum(lw * prices[w]["petrol"][0] / 100 for w in wks)
    nominal = sum(lw * (prices[w]["petrol"][0] - prices[w - dt.timedelta(days=364)]["petrol"][0]) / 100 for w in wks)
    want = [("petrol total B10", ce["B10"].value, t["total"]), ("estimated part E15", ce["E15"].value, t["estimated"]),
            ("estimated weeks E14", ce["E14"].value, res["window"]["est_weeks"]),
            ("per person H10", ce["H10"].value, t["total"] * 1e6 / B.POPULATION["value"]),
            ("per day E10", ce["E10"].value, t["per_day"]),
            ("average petrol car D18", pv["D18"].value, car["gbp"]),
            ("50 L fill, 2026 prices D13", pv["D13"].value, 50 * (pn - py * ratio) / 100),
            ("50 L fill, as paid D14", pv["D14"].value, 50 * (pn - py) / 100),
            ("petrol cost in window D20", pv["D20"].value, pet_cost),
            ("BEV cost in window D21", pv["D21"].value, bev_cost),
            ("car, not adjusted D23", pv["D23"].value, nominal)]
    bad = []
    for lab, got, exp in want:
        ok = isinstance(got, (int, float)) and abs(got - exp) <= 1e-9 * max(1, abs(exp))
        print(f"  [{'ok' if ok else 'FAIL'}] {lab}: workbook {got} vs expected {exp:,.4f}")
        if not ok:
            bad.append(lab)
    errs = [f"{ws.title}!{c.coordinate}" for ws in g.worksheets for r_ in ws.iter_rows() for c in r_
            if isinstance(c.value, str) and c.value.startswith("#")]
    if errs:
        print("  formula errors:", errs[:8])
    return not bad and not errs


def main():
    end = dt.date.fromisoformat(sys.argv[sys.argv.index("--end") + 1]) if "--end" in sys.argv else max(B.load_prices())
    stage = Path(tempfile.mkdtemp()) / OUT.name
    build(stage, end)
    if "--check" in sys.argv:
        recalc(stage)
        if not check(stage, end):
            sys.exit(f"STOP: the petrol workbook disagrees with the tracker; not written. Staged copy: {stage}")
    try:
        shutil.copy2(stage, OUT)
    except PermissionError:
        sys.exit(f"STOP: {OUT.name} is open (probably in Excel); close it and run again. Checked copy left at {stage}")
    print(f"  wrote {OUT.relative_to(ROOT)} (window w/c 2 Mar - w/c {end:%d %b %Y})")


if __name__ == "__main__":
    main()
