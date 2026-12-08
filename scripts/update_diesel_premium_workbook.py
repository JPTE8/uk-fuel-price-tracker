"""Extend fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx to the latest DESNZ week, keeping its own formulas.

    uv run --with openpyxl --with pywin32 python scripts/update_diesel_premium_workbook.py [--end YYYY-MM-DD]

Why this exists: the workbook's own build (build_diesel_premium.py) needs pandas, which is
blocked on this machine. This script edits the workbook IN EXCEL (a separate, hidden Excel
process, never the user's open one), so charts, the C8 drop-down and every formula survive:

  * Prices_Weekly, CPI, Volumes, Calc_Economy and Calc_PerVehicle hold fixed ranges (e.g.
    Prices_Weekly!$A$3:$A$145). New rows are INSERTED INSIDE each range, so Excel stretches
    every reference, the chart series and the drop-down list by itself; the new rows get the
    same formulas as the row above (FillDown).
  * Input values are rewritten from the tracker's fetched files (data/fuel_price_tracker/:
    DESNZ weekly prices, ONS CPI) and the HMRC bulletin, so DESNZ revisions are picked up.
  * Params C8 (the one window control) moves to the latest week (or --end).
  * One deliberate formula change (2026-11-05): VAT on electricity is now per Ofgem quarter
    (Params D24:D27), because VAT was removed from 1 Oct 2026. Calc_PerVehicle column G divides
    by that quarter's VAT instead of the single 5% in C29.

It works on a staging copy, recalculates in Excel, checks the headline against the tracker's
compute() on the same inputs (must agree to 1e-9), and only then replaces the live file. The
September version is kept, untouched, in fuel_prices/diesel_premium/_frozen/ for check_fuel_price_tracker.py.
"""
import datetime as dt
import re
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_fuel_price_tracker as B  # noqa: E402  (loaders + compute, the same method)

sys.stdout.reconfigure(encoding="utf-8")
ROOT = B.ROOT
WB = ROOT / "fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx"
FIRST_WEEK = dt.date(2024, 1, 1)      # Prices_Weekly row 3
FIRST_MONTH = dt.date(2024, 1, 1)     # CPI and Volumes row 3
OFGEM_OCT26 = (dt.date(2026, 10, 1), 26.32, 0.0,
               "ofgem.gov.uk/news/changes-energy-price-cap-between-1-october-and-31-december-2026 (no VAT 1 Oct 2026 - 31 Mar 2027)")


def last_row(ws, col=1, start=3):
    r = start
    while ws.Cells(r + 1, col).Value is not None:
        r += 1
    return r


def grow(ws, last, needed, first=3):
    """Insert rows INSIDE the block first..last (above its last row) until it has `needed` rows.
    Returns the new last row."""
    have = last - first + 1
    add = needed - have
    if add > 0:
        ws.Rows(f"{last}:{last + add - 1}").Insert()
    return first + needed - 1


def xl_date(d):
    """Excel serial day number. Passing datetimes through COM shifts summer dates to 23:00 the day
    before (local-time conversion), which breaks every MATCH on dates; serials don't."""
    return float((d - dt.date(1899, 12, 30)).days)


def main():
    import pythoncom
    import win32com.client as win32

    prices = B.load_prices()
    cpi, cpi_rel = B.load_cpi()
    hmrc_path, hmrc = B.load_hmrc()
    end = dt.date.fromisoformat(sys.argv[sys.argv.index("--end") + 1]) if "--end" in sys.argv else max(prices)
    weeks_all = sorted(d for d in prices if d >= FIRST_WEEK)
    win = [B.START + dt.timedelta(days=7 * i) for i in range((end - B.START).days // 7 + 1)]
    if end >= B.START + dt.timedelta(days=364):
        sys.exit("STOP: from w/c 1 Mar 2027 the baseline would be a crisis week; the workbook has no two-year rule (the tracker does)")
    months_needed = B.month_of(end + dt.timedelta(days=6))
    vol_months = []
    m = FIRST_MONTH
    while m <= months_needed:
        vol_months.append(m)
        m = B.month_add(m, 1)
    cpi_months = sorted(m for m in cpi if m >= FIRST_MONTH)

    stage = Path(tempfile.mkdtemp()) / WB.name
    shutil.copy2(WB, stage)
    pythoncom.CoInitialize()
    xl = win32.DispatchEx("Excel.Application")   # own process: never touches the user's Excel
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(str(stage))
        S = {ws.Name: ws for ws in wb.Worksheets}

        # ---- Prices_Weekly: all weeks from Jan 2024, values A:G, formulas H:K
        pw = S["Prices_Weekly"]
        last = grow(pw, last_row(pw), len(weeks_all))
        vals = [(xl_date(d), prices[d]["petrol"][0], prices[d]["diesel"][0], prices[d]["petrol"][1],
                 prices[d]["diesel"][1], prices[d]["petrol"][2], prices[d]["diesel"][2]) for d in weeks_all]
        pw.Range(f"A3:G{last}").Value = vals
        pw.Range(f"H3:K{last}").FillDown()

        # ---- CPI
        cp = S["CPI"]
        lastc = grow(cp, last_row(cp), len(cpi_months))
        cp.Range(f"A3:B{lastc}").Value = [(xl_date(m), cpi[m]) for m in cpi_months]
        cp.Range("A1").Value = f"ONS CPI index D7BT (all items, 2015=100), MM23. Release {cpi_rel}."

        # ---- Volumes: measured months from HMRC; later months are T&E estimates (formulas)
        vo = S["Volumes"]
        lastv = grow(vo, last_row(vo), len(vol_months))
        for i, mth in enumerate(vol_months):
            r = 3 + i
            vo.Cells(r, 1).Value = xl_date(mth)
            if mth in hmrc:
                vo.Cells(r, 2).Value = hmrc[mth]["diesel"]
                vo.Cells(r, 3).Value = hmrc[mth]["petrol"]
                vo.Cells(r, 5).Formula = f"=B{r}"
                vo.Cells(r, 6).Formula = f"=C{r}"
            else:
                vo.Cells(r, 2).Value = None
                vo.Cells(r, 3).Value = None
                vo.Cells(r, 5).Formula = f"=E{r - 12}*$K$10"
                vo.Cells(r, 6).Formula = f"=F{r - 12}*$K$11"
            vo.Cells(r, 4).Formula = f'=IF(B{r}<>"","Measured","Estimated")'
            vo.Cells(r, 7).Formula = f"=E{r}*Params!$C$44"
            vo.Cells(r, 8).Formula = f"=F{r}*Params!$C$47"
            vo.Cells(r, 1).NumberFormat = vo.Cells(3, 1).NumberFormat
        vo.Range("A1").Value = (f"HMRC Hydrocarbon Oils Bulletin ({hmrc_path.name}), Table 2c: duty-paid clearances by calendar "
                                "month, million litres, UK. Fossil 'Diesel' and 'Unleaded petrol' columns only.")

        # ---- Calc_Economy weekly block (row 30 on) and Calc_PerVehicle block (row 40 on)
        ce = S["Calc_Economy"]
        laste = grow(ce, last_row(ce, 2, 30), len(win), first=30)
        ce.Range(f"B30:B{laste}").Value = [(xl_date(d),) for d in win]
        ce.Range(f"C30:X{laste}").FillDown()
        pv = S["Calc_PerVehicle"]
        lastp = grow(pv, last_row(pv, 2, 40), len(win), first=40)
        pv.Range(f"B40:M{lastp}").FillDown()

        # ---- Params: window, Oct-Dec 2026 Ofgem cap, VAT per quarter
        pa = S["Params"]
        pa.Range("C8").Value = xl_date(end)
        r_oct = None
        for r in range(24, 28):
            v = pa.Cells(r, 2).Value
            if v is not None and (v.year, v.month, v.day) == (2026, 10, 1):
                r_oct = r
        if r_oct is None:
            sys.exit("STOP: Params has no 1 Oct 2026 Ofgem row (B24:B27)")
        pa.Cells(r_oct, 3).Value = OFGEM_OCT26[1]
        pa.Cells(r_oct, 5).Value = OFGEM_OCT26[3]
        pa.Range("D23").Value = "VAT included"
        for r in range(24, 28):
            pa.Cells(r, 4).Value = 0.0 if r == r_oct else 0.05
            pa.Cells(r, 4).NumberFormat = "0%"
        pa.Range("C23").Value = "p/kWh as paid"
        pa.Range("B22").Value = ("Ofgem price cap, GB average unit rate, Direct Debit, as households pay it (5% VAT to Sep 2026; "
                                 "no VAT 1 Oct 2026 - 31 Mar 2027, column D). The workbook strips each quarter's VAT, to match the "
                                 "ex-VAT diesel price a VAT-registered van operator pays. Standing charge left out (it is paid whether "
                                 "or not a van is charged).")
        pa.Range("B29").Value = "VAT on domestic electricity: now per quarter in D24:D27 (5 Nov 2026)"
        pa.Range("C29").Value = None
        pa.Range("E29").Value = "Was one 5% rate; VAT came off electricity on 1 Oct 2026."
        for r in range(40, lastp + 1):
            pv.Cells(r, 7).Formula = (f"=IF(ISNUMBER(Params!$C$30),Params!$C$30,INDEX(Params!$C$24:$C$27,MATCH($B{r},Params!$B$24:$B$27,1))"
                                      f"/(1+INDEX(Params!$D$24:$D$27,MATCH($B{r},Params!$B$24:$B$27,1))))")

        # ---- Notes
        no = S["Notes"]
        today = dt.date.today()
        no.Range("B3").Value = ("UK recreation of T&E, 'A continent squeezed' (23 Sep 2026), methodology pp20-22. Built by "
                                f"scripts/build_diesel_premium.py on 01 Oct 2026; extended to w/c {end:%d %b %Y} on {today:%d %b %Y} by "
                                "scripts/update_diesel_premium_workbook.py (same formulas; rows inserted inside each range). The "
                                "September version is in fuel_prices/diesel_premium/_frozen/.")
        c7 = str(no.Range("C7").Value or "")
        no.Range("C7").Value = re.sub(r"throughout Mar 2025-[A-Z][a-z]{2} \d{4}", f"throughout Mar 2025-{end:%b %Y}", c7)
        c11 = str(no.Range("C11").Value or "")
        no.Range("C11").Value = re.split(r" (?:Fetched|Release) ", c11)[0] + f" Release {cpi_rel}; fetched {today:%Y-%m-%d}."
        c13 = str(no.Range("C13").Value or "")
        no.Range("C13").Value = (f"Default: w/c 2 Mar - w/c {end:%d %b %Y} (the latest DESNZ week at the last update). One control: "
                                 "Params C8." + (c13[c13.index(" T&E's EU window"):] if " T&E's EU window" in c13 else ""))
        c17 = str(no.Range("C17").Value or "")
        if "per quarter" not in c17:
            no.Range("C17").Value = c17 + " Electricity VAT is stripped per Ofgem quarter (Params D24:D27): none from 1 Oct 2026."

        dv = None
        try:
            dv = pa.Range("C8").Validation.Formula1
        except Exception:  # noqa: BLE001
            pass
        # Calc_Economy had panes frozen at C30 (rows 1-29 pinned): on a laptop screen those rows fill
        # the window, so the sheet looked stuck. Unfreeze (user, 2026-11-05).
        S["Calc_Economy"].Activate()
        wb.Windows(1).FreezePanes = False
        S["Calc_Economy"].Range("A1").Select()
        wb.Windows(1).ScrollRow = 1
        xl.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=True)
    finally:
        xl.Quit()
        pythoncom.CoUninitialize()
    print(f"  staged and recalculated: {stage}  (C8 drop-down list: {dv})")

    # ---- check the staged file against the tracker's compute() on the same inputs
    g = openpyxl.load_workbook(stage, data_only=True, read_only=True)
    ce, pv, pa = g["Calc_Economy"], g["Calc_PerVehicle"], g["Params"]
    res = B.compute(prices, hmrc, cpi, B.load_dukes(), B.load_ghg(), end)
    t = res["totals"]
    van = next(s for s in res["sizes"] if s["label"] == "Average diesel van")["gbp"]
    fails = []
    for label, got, want in [("diesel total B10", ce["B10"].value, t["diesel"]["total"]),
                             ("diesel estimated E15", ce["E15"].value, t["diesel"]["estimated"]),
                             ("petrol total H10", ce["H10"].value, t["petrol"]["total"]),
                             ("all road fuel K10", ce["K10"].value, t["all"]["total"]),
                             ("estimated weeks E14", ce["E14"].value, res["window"]["est_weeks"]),
                             ("average van D18", pv["D18"].value, van)]:
        ok = got is not None and abs(got - want) <= 1e-9 * max(1, abs(want))
        print(f"  [{'ok' if ok else 'FAIL'}] {label}: workbook {got:,.4f} vs tracker {want:,.4f}" if got is not None else f"  [FAIL] {label}: empty")
        if not ok:
            fails.append(label)
    wk = res["weeks"]
    car = 10_000 * 7 / 365 * 6.91 / 100 * sum(w["diesel"]["pump_extra"] for w in wk) / 100
    ok = abs(pv["D31"].value - car) < 1e-9 * car
    print(f"  [{'ok' if ok else 'FAIL'}] car at T&E's 6.91 L/100km D31: {pv['D31'].value:,.4f} vs {car:,.4f}")
    if not ok:
        fails.append("D31")
    print(f"  window {pa['C7'].value:%d %b} - w/c {pa['C8'].value:%d %b %Y}; eVan saving D22 £{pv['D22'].value:,.2f}; "
          f"50 L fill extra D13 £{pv['D13'].value:,.2f}")
    if fails:
        sys.exit(f"STOP: staged workbook disagrees with the tracker ({', '.join(fails)}); live file NOT replaced: {stage}")
    try:
        shutil.copy2(stage, WB)
    except PermissionError:
        sys.exit(f"STOP: {WB.name} is open (probably in Excel); close it and run again. Checked copy left at {stage}")
    print(f"  replaced {WB.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
