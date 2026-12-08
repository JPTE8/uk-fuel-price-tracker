"""Build fuel_prices/local_authorities/UK_LA_Car_Fuel_Costs.xlsx: what each local authority's
cars cost to fuel a year if they were all petrol, if they were all BEVs, and today (actual
petrol/BEV split), with the GB best and worst five and Wigan (Makerfield) and Sheffield.

    uv run --with openpyxl --with pywin32 python scripts/build_la_fuel_costs.py [--check]

Sources (downloaded by the user's request 2026-11-09 to data/la_cars/):
  DfT VEH0105  licensed vehicles by body type, fuel, keepership and local authority (thousands)
  DfT VEH0142  licensed plug-in vehicles by body type, fuel, keepership and local authority
  latest quarter in both: 2026 Q2 (end June 2026)
Per-car costs: the T&E fuel price tracker's average car (data/fuel_price_tracker/tracker_results.json):
DESNZ pump price (latest week), DESNZ 2026 GHG average-car fuel use, Ofgem price cap, 10,000 km a year.

Choices (stated on the Read_me):
  * Areas are compared on PRIVATELY KEPT cars. Company cars (half of all BEVs) are registered where
    the leasing company is, not where the car is driven: on all cars Westminster is 58% BEV and Windsor
    and Maidenhead 40% (499k cars). UK totals use all cars.
  * "Fossil" = every car that is not battery electric (petrol, diesel, hybrids, plug-in hybrids, range
    extenders, other), costed at the average petrol car. Diesel costs about the same per mile
    (21.4p vs 21.6p); hybrids less, so the fossil cost is a slight overstatement.
  * Best/worst five: Great Britain only (the ZEV mandate covers GB, not Northern Ireland), areas with
    at least 10,000 private cars, ranked by BEV share of private cars.
  * Wigan stands in for Makerfield (a constituency inside Wigan borough); this data is by council.
Every result is a live formula; --check recalculates in a separate hidden Excel and compares with a
Python re-derivation. STANDALONE: DfT / DESNZ / Ofgem only. Never Dataforce or New AutoMotive.
"""
import csv
import json
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "data" / "la_cars"
OUT_DIR = ROOT / "fuel_prices" / "local_authorities"
OUT = OUT_DIR / "UK_LA_Car_Fuel_Costs.xlsx"
TRACKER = ROOT / "data" / "fuel_price_tracker" / "tracker_results.json"
Q = "2026 Q2"
LOWER = ("E06", "E07", "E08", "E09", "W06", "S12", "N09")
MIN_CARS = 10_000
SPOT = [("Wigan", "Wigan (includes Makerfield)"), ("Sheffield", "Sheffield (includes Sheffield Heeley)")]
U_0105 = "DfT VEH0105, licensed cars by fuel and keepership, " + Q
U_0142 = "DfT VEH0142, licensed plug-in cars by fuel and keepership, " + Q

T_ = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
O_ = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"


def ods_rows(path, sheet):
    with zipfile.ZipFile(path) as z, z.open("content.xml") as f:
        cur = None
        for ev, el in ET.iterparse(f, events=("start", "end")):
            if ev == "start" and el.tag == T_ + "table":
                cur = el.get(T_ + "name")
            elif ev == "end" and el.tag == T_ + "table-row":
                if cur == sheet:
                    vals = []
                    for c in el:
                        if c.tag in (T_ + "table-cell", T_ + "covered-table-cell"):
                            v = c.get(O_ + "value")
                            if v is None:
                                v = "".join(c.itertext()) or None
                            vals.extend([v] * min(int(c.get(T_ + "number-columns-repeated", "1")), 50))
                    yield vals
                el.clear()


def load(fname, sheet, scale):
    """{(code, name): {(fuel, keepership): value}} for cars, lower-tier areas and the UK, latest quarter."""
    out, hdr = {}, None
    for v in ods_rows(SRC / fname, sheet):
        if hdr is None:
            if v and v[0] == "Units":
                hdr = v
                if hdr[7] != Q:
                    sys.exit(f"STOP: {fname} latest quarter is {hdr[7]}, expected {Q}; update Q")
            continue
        if len(v) < 8 or v[1] != "Cars":
            continue
        code, name = v[5], v[6]
        if code[:3] not in LOWER and name != "United Kingdom":
            continue
        out.setdefault((code, name), {})[(v[2], v[3])] = float(v[7]) * scale
    return out


# ---------------------------------------------------------------- styles
F_T = Font(name="Calibri", size=18, bold=True, color="1A1A19")
F_H = Font(name="Calibri", size=12, bold=True, color="59152C")
F_B = Font(name="Calibri", size=10, color="1A1A19")
F_BB = Font(name="Calibri", size=10, bold=True, color="1A1A19")
F_IN = Font(name="Calibri", size=10, bold=True, color="0000CC")
F_N = Font(name="Calibri", size=9, italic=True, color="8A8983")
F_HD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
F_BIG = Font(name="Calibri", size=16, bold=True, color="0B4F6C")
FILL_IN = PatternFill("solid", fgColor="FFF7D6")
FILL_HD = PatternFill("solid", fgColor="0B4F6C")
FILL_RES = PatternFill("solid", fgColor="E6F5EC")
FILL_SPOT = PatternFill("solid", fgColor="F8E1EB")
FILL_NI = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="D6CBC1")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
GBP, GBPM, PCT = '"£"#,##0', '"£"#,##0.0"m"', "0.0%"


def put(ws, addr, v, font=F_B, fmt=None, fill=None, wrap=False, box=False):
    c = ws[addr]
    c.value, c.font = v, font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap:
        c.alignment = WRAP
    if box:
        c.border = BOX
    return c


def header(ws, row, col0, names):
    for j, n in enumerate(names):
        c = ws.cell(row, col0 + j, n)
        c.font, c.fill, c.alignment = F_HD, FILL_HD, Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[row].height = 42


def build(path):
    tr = json.loads(TRACKER.read_text())
    week = tr["prices"]["latest"]
    pump = tr["prices"]["now"]["petrol"]["pump"]
    l100 = tr["running"]["l100"]["petrol"]
    kwh = tr["running"]["kwh_km"]
    cap = tr["running"]["elec_now"]
    a = load("veh0105.ods", "VEH0105", 1000)
    b = load("veh0142.ods", "VEH0142", 1)
    areas = sorted(k for k in a if k[0][:3] in LOWER)
    uk = next(k for k in a if k[1] == "United Kingdom")

    wb = openpyxl.Workbook()
    rd = wb.active
    rd.title = "Read_me"
    pc = wb.create_sheet("Per_car")
    la = wb.create_sheet("Local_authorities")
    bw = wb.create_sheet("Best_and_worst")
    ukt = wb.create_sheet("UK_total")
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False

    # ------------------------------------------------------------ Per_car
    put(pc, "B2", "What one car costs to fuel for a year: petrol vs a BEV charged at home", F_T)
    put(pc, "B3", "The average car from the T&E fuel price tracker, at this week's pump price and the Ofgem price cap. "
                  "Blue-on-yellow cells are inputs; change them to test other assumptions.", F_N)
    rows = [("km", "Distance a car drives a year", 10_000, "km", "T&E's EU assumption, as the fuel price tracker (about 6,200 miles). "
             "Set 11,265 for 7,000 miles.", True, "#,##0"),
            ("pump", "Petrol pump price", pump, "p/litre", f"DESNZ weekly road fuel prices, week of {week}", True, "0.00"),
            ("l100", "Average petrol car fuel use", l100, "L/100 km", "DESNZ GHG conversion factors 2026, average car, petrol "
             "(kg CO2e per km / kg per litre)", True, "0.00"),
            ("kwh", "Average BEV electricity use", kwh, "kWh/km", "DESNZ GHG conversion factors 2026, SECR kWh UK electricity for EVs, "
             "average car, BEV", True, "0.00000"),
            ("cap", "Home electricity price", cap["rate"], "p/kWh", f"Ofgem price cap from {cap['start']}, GB average unit rate, "
             "Direct Debit, as paid (no VAT 1 Oct 2026 - 31 Mar 2027). Standing charge left out.", True, "0.00"),
            ("p", "Step 1. A year of petrol", "=C5*C7/100*C6/100", "£", "km x L/100km / 100 x pence / 100", False, GBP),
            ("e", "Step 2. A year of electricity, BEV at home", "=C5*C8*C9/100", "£", "km x kWh/km x pence / 100", False, GBP),
            ("s", "Step 3. Saving a year from a BEV", "=C10-C11", "£", "step 1 - step 2", False, GBP)]
    R = {}
    for i, (k, lab, v, unit, src, is_in, fmt) in enumerate(rows):
        r = 5 + i
        put(pc, f"B{r}", lab, F_BB if not is_in else F_B)
        put(pc, f"C{r}", v, F_IN if is_in else F_BIG if k in ("p", "e", "s") else F_BB, fmt, FILL_IN if is_in else FILL_RES, box=True)
        put(pc, f"D{r}", unit, F_N)
        put(pc, f"E{r}", src, F_N, wrap=True)
        R[k] = f"Per_car!$C${r}"
    put(pc, "B14", "Diesel costs about the same per mile as petrol on these prices (21.4p vs 21.6p); hybrids and plug-in hybrids "
                   "less. Costing every non-BEV car as petrol is therefore a slight overstatement of today's fossil fuel bill.", F_N, wrap=True)
    pc.merge_cells("B14:E14")
    pc.row_dimensions[14].height = 30
    for col, w in zip("ABCDE", (2, 44, 13, 10, 90)):
        pc.column_dimensions[col].width = w

    # ------------------------------------------------------------ Local_authorities
    put(la, "B2", "Local authorities: privately kept cars, fuel bill a year", F_T)
    put(la, "B3", f"Cars: {U_0105} (private keepership). BEVs: {U_0142} (battery electric, private keepership). Costs a year at the "
                  "Per_car figures. Fossil = every non-BEV car, costed as petrol. Pink rows: Wigan (includes Makerfield) and "
                  "Sheffield. Grey rows: Northern Ireland (outside the GB ZEV mandate; left out of the best/worst five).", F_N, wrap=True)
    la.merge_cells("B3:Q3")
    la.row_dimensions[3].height = 30
    header(la, 5, 2, ["ONS code", "Local authority", "Country", "Private cars", "of which BEVs", "BEV share",
                      "All petrol: fuel a year £m", "All BEV: electricity a year £m", "Today: fuel + electricity a year £m",
                      "Saved a year already by today's BEVs £m", "Still to save a year if every car were a BEV £m",
                      "Saving per car if all switched £", "In ranking (GB, 10,000+ cars)", "Rank key"])
    r0 = 6
    country = {"E": "England", "W": "Wales", "S": "Scotland", "N": "Northern Ireland"}
    spot_names = {n for n, _ in SPOT}
    for i, (code, name) in enumerate(areas):
        r = r0 + i
        cars = a[(code, name)].get(("Total", "Private"), 0.0)
        bev = b.get((code, name), {}).get(("Battery electric", "Private"), 0.0)
        cells = [code, name, country[code[0]], round(cars), round(bev), f"=F{r}/E{r}",
                 f"=E{r}*{R['p']}/1000000", f"=E{r}*{R['e']}/1000000",
                 f"=((E{r}-F{r})*{R['p']}+F{r}*{R['e']})/1000000", f"=F{r}*{R['s']}/1000000",
                 f"=(E{r}-F{r})*{R['s']}/1000000", f"={R['s']}",
                 f'=IF(AND(D{r}<>"Northern Ireland",E{r}>={MIN_CARS}),"Yes","No")', f'=IF(N{r}="Yes",G{r}+ROW()*1E-12,"")']
        for j, v in enumerate(cells):
            c = la.cell(r, 2 + j, v)
            c.font = F_IN if j in (3, 4) else F_B
            c.number_format = {3: "#,##0", 4: "#,##0", 5: PCT, 6: GBPM, 7: GBPM, 8: GBPM, 9: GBPM, 10: GBPM, 11: GBP}.get(j, "General")
            if name in spot_names:
                c.fill = FILL_SPOT
            elif code.startswith("N"):
                c.fill = FILL_NI
    r1 = r0 + len(areas) - 1
    tr_ = r1 + 1
    put(la, f"C{tr_}", f"All {len(areas)} areas (privately kept cars)", F_BB)
    for col in "EFHIJKL":
        put(la, f"{col}{tr_}", f"=SUM({col}{r0}:{col}{r1})", F_BB, la[f"{col}{r0}"].number_format)
    put(la, f"G{tr_}", f"=F{tr_}/E{tr_}", F_BB, PCT)
    la.freeze_panes = "D6"
    for col, w in zip("ABCDEFGHIJKLMNO", (2, 11, 30, 15, 12, 11, 9, 13, 13, 14, 14, 15, 12, 11, 8)):
        la.column_dimensions[col].width = w
    la.column_dimensions["O"].hidden = True
    rng = lambda col: f"Local_authorities!${col}${r0}:${col}${r1}"  # noqa: E731

    # ------------------------------------------------------------ Best_and_worst
    put(bw, "B2", "Best and worst five for BEVs, and Wigan and Sheffield", F_T)
    put(bw, "B3", f"Great Britain, areas with at least {MIN_CARS:,} privately kept cars, ranked by the BEV share of private cars "
                  f"({Q}). The pound figures are each area's private cars a year at the Per_car costs.", F_N, wrap=True)
    bw.merge_cells("B3:J3")
    bw.row_dimensions[3].height = 28
    cols = [("Local authority", "C", None), ("Private cars", "E", "#,##0"), ("BEVs", "F", "#,##0"), ("BEV share", "G", PCT),
            ("Today £m a year", "J", GBPM), ("Saved already £m a year", "K", GBPM), ("Still to save £m a year", "L", GBPM),
            ("If all petrol £m", "H", GBPM), ("If all BEV £m", "I", GBPM)]
    key = rng("O")

    def block(r, title, fn, n=5):
        put(bw, f"B{r}", title, F_H)
        header(bw, r + 1, 2, ["Rank"] + [c[0] for c in cols])
        for k in range(1, n + 1):
            rr = r + 1 + k
            bw.cell(rr, 2, k).font = F_BB
            for j, (_, col, fmt) in enumerate(cols):
                c = bw.cell(rr, 3 + j, f"=INDEX({rng(col)},MATCH({fn}({key},{k}),{key},0))")
                c.font, c.border = F_B, BOX
                if fmt:
                    c.number_format = fmt
        return r + 2 + n + 1

    r = block(5, "Best five: highest BEV share", "LARGE")
    r = block(r, "Worst five: lowest BEV share", "SMALL")
    put(bw, f"B{r}", "Wigan (Makerfield) and Sheffield (Louise Haigh's seat, Sheffield Heeley)", F_H)
    header(bw, r + 1, 2, ["Rank of " + f"=COUNT({key})"] + [c[0] for c in cols])
    bw.cell(r + 1, 2).value = "Rank (1 = highest share)"
    for i, (nm, label) in enumerate(SPOT):
        rr = r + 2 + i
        c = bw.cell(rr, 2, f"=RANK(INDEX({key},MATCH(\"{nm}\",{rng('C')},0)),{key},0)&\" of \"&COUNT({key})")
        c.font = F_BB
        for j, (_, col, fmt) in enumerate(cols):
            v = label if col == "C" else f"=INDEX({rng(col)},MATCH(\"{nm}\",{rng('C')},0))"
            c = bw.cell(rr, 3 + j, v)
            c.font, c.border, c.fill = F_BB if col == "C" else F_B, BOX, FILL_SPOT
            if fmt:
                c.number_format = fmt
    put(bw, f"B{r + 5}", "Northern Ireland's councils have the lowest shares in the UK but sit outside the GB ZEV mandate, so they "
                         "are left out here (see Local_authorities, grey rows).", F_N, wrap=True)
    bw.merge_cells(f"B{r + 5}:J{r + 5}")
    for col, w in zip("ABCDEFGHIJK", (2, 22, 38, 12, 10, 9, 13, 14, 14, 13, 12)):
        bw.column_dimensions[col].width = w

    # ------------------------------------------------------------ UK_total
    put(ukt, "B2", "The UK: every licensed car", F_T)
    put(ukt, "B3", "All licensed cars in the UK (private and company), at the Per_car costs. National totals include company cars "
                   "and cars whose area is unknown, so they are larger than the sum of the areas on Local_authorities.", F_N, wrap=True)
    ukt.merge_cells("B3:E3")
    ukt.row_dimensions[3].height = 30
    cars_uk = a[uk][("Total", "Total")]
    bev_uk = b[uk][("Battery electric", "Total")]
    lines = [("Licensed cars, UK", round(cars_uk), "#,##0", True, U_0105 + ", all keepers"),
             ("of which battery electric", round(bev_uk), "#,##0", True, U_0142 + ", all keepers"),
             ("BEV share", "=C6/C5", PCT, False, ""),
             ("If every car ran on petrol: fuel a year", f"=C5*{R['p']}/1000000000", '"£"#,##0.0"bn"', False, "cars x Per_car step 1"),
             ("If every car were a BEV: electricity a year", f"=C5*{R['e']}/1000000000", '"£"#,##0.0"bn"', False, "cars x Per_car step 2"),
             ("Difference a year", "=C8-C9", '"£"#,##0.0"bn"', False, "what switching every car would save, at this week's prices"),
             ("Today's split: fuel + electricity a year", f"=((C5-C6)*{R['p']}+C6*{R['e']})/1000000000", '"£"#,##0.0"bn"', False,
              "non-BEV cars as petrol, BEVs at home"),
             ("Saved a year already by today's BEVs", f"=C6*{R['s']}/1000000000", '"£"#,##0.00"bn"', False, ""),
             ("Still to save a year", f"=(C5-C6)*{R['s']}/1000000000", '"£"#,##0.0"bn"', False, ""),
             ("Saving per car", f"={R['s']}", GBP, False, "Per_car step 3")]
    for i, (lab, v, fmt, is_in, src) in enumerate(lines):
        rr = 5 + i
        put(ukt, f"B{rr}", lab, F_BB if not is_in else F_B)
        put(ukt, f"C{rr}", v, F_IN if is_in else F_BIG, fmt, FILL_IN if is_in else FILL_RES, box=True)
        put(ukt, f"D{rr}", src, F_N)
    for col, w in zip("ABCD", (2, 44, 16, 70)):
        ukt.column_dimensions[col].width = w

    # ------------------------------------------------------------ Read_me
    put(rd, "B2", "What local areas' cars cost to fuel: petrol vs BEVs", F_T)
    text = [
        "What it shows: for every council area, the fuel bill a year for its privately kept cars if they all ran on petrol, if "
        "they were all BEVs charged at home, and today (actual BEV share), so the saving BEVs already make and the saving still "
        "on the table. Plus the UK total for all 34.9 million cars, the GB best and worst five, and Wigan (Makerfield) and Sheffield.",
        "Why private cars for areas: DVLA records company cars (half of all BEVs) where the leasing company is registered, not where "
        "they are driven. On all cars Westminster shows 58% BEVs and Windsor and Maidenhead 40% (499,000 cars): leasing addresses. "
        "Privately kept cars show where households have actually switched.",
        "Assumptions: every car drives 10,000 km a year (T&E's assumption; DfT does not publish mileage by council), average DESNZ fuel "
        "use, this week's petrol price and the Ofgem cap. Every non-BEV car is costed as petrol (diesel costs about the same per "
        "mile; hybrids less), so today's fossil bill is slightly overstated. Plug-in hybrids count as fossil. Change the inputs on Per_car.",
        "Not a forecast and not a measured bill: an illustration of running costs on today's prices. Mileage, tariffs and car "
        "sizes differ between areas.",
        f"Sources: {U_0105}; {U_0142}; DESNZ weekly road fuel prices (week of {week}); DESNZ GHG conversion factors 2026; Ofgem "
        "price cap. Build and check: scripts/build_la_fuel_costs.py --check. Never mix with Dataforce or New AutoMotive figures.",
    ]
    for i, t in enumerate(text):
        put(rd, f"B{4 + i}", t, F_B, wrap=True)
        rd.row_dimensions[4 + i].height = 46
    rd.column_dimensions["A"].width, rd.column_dimensions["B"].width = 2, 130
    wb.save(path)
    return dict(areas=areas, a=a, b=b, uk=uk, pump=pump, l100=l100, kwh=kwh, cap=cap["rate"], r0=r0, r1=r1)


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


def check(path, d):
    """Re-derive in Python and compare with Excel's values."""
    p = 10_000 * d["l100"] / 100 * d["pump"] / 100
    e = 10_000 * d["kwh"] * d["cap"] / 100
    s = p - e
    rows = []
    for code, name in d["areas"]:
        cars = round(d["a"][(code, name)].get(("Total", "Private"), 0.0))
        bev = round(d["b"].get((code, name), {}).get(("Battery electric", "Private"), 0.0))
        rows.append((name, code, cars, bev))
    ranked = sorted([r for r in rows if not r[1].startswith("N") and r[2] >= MIN_CARS], key=lambda r: r[3] / r[2])
    g = openpyxl.load_workbook(path, data_only=True, read_only=True)
    pc, bw, ukt, la = g["Per_car"], g["Best_and_worst"], g["UK_total"], g["Local_authorities"]
    fails = []

    def ok(label, got, want, tol=1e-9):
        good = isinstance(got, (int, float)) and abs(got - want) <= tol * max(1, abs(want))
        print(f"  [{'ok' if good else 'FAIL'}] {label}: {got} vs {want}")
        if not good:
            fails.append(label)
    ok("petrol a year", pc["C10"].value, p)
    ok("BEV a year", pc["C11"].value, e)
    ok("saving a year", pc["C12"].value, s)
    cars_uk, bev_uk = d["a"][d["uk"]][("Total", "Total")], d["b"][d["uk"]][("Battery electric", "Total")]
    ok("UK all petrol £bn", ukt["C8"].value, round(cars_uk) * p / 1e9)
    ok("UK difference £bn", ukt["C10"].value, round(cars_uk) * s / 1e9)
    ok("UK saved already £bn", ukt["C12"].value, round(bev_uk) * s / 1e9)
    tot_cars = sum(r[2] for r in rows)
    ok("areas: private cars total", la.cell(d["r1"] + 1, 5).value, tot_cars)
    best = [r[0] for r in ranked[::-1][:5]]
    worst = [r[0] for r in ranked[:5]]
    got_best = [bw.cell(7 + k, 3).value for k in range(5)]
    got_worst = [bw.cell(15 + k, 3).value for k in range(5)]
    print("  best five:", got_best)
    print("  worst five:", got_worst)
    if got_best != best:
        fails.append("best five")
        print("   expected", best)
    if got_worst != worst:
        fails.append("worst five")
        print("   expected", worst)
    for nm, _ in SPOT:
        r = next(x for x in rows if x[0] == nm)
        rank = [x[0] for x in ranked[::-1]].index(nm) + 1
        print(f"  {nm}: {r[3]:,} BEVs of {r[2]:,} private cars ({r[3] / r[2]:.1%}), rank {rank} of {len(ranked)}; "
              f"today £{((r[2] - r[3]) * p + r[3] * e) / 1e6:,.1f}m, saved £{r[3] * s / 1e6:,.1f}m, still to save £{(r[2] - r[3]) * s / 1e6:,.1f}m")
    errs = [f"{ws.title}!{c.coordinate}" for ws in g.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]
    if errs:
        fails.append("formula errors " + ", ".join(errs[:5]))
    return fails


def main():
    stage = Path(tempfile.mkdtemp()) / OUT.name
    d = build(stage)
    if "--check" in sys.argv:
        recalc(stage)
        fails = check(stage, d)
        if fails:
            sys.exit(f"STOP: {fails}; not written. Staged: {stage}")
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    try:
        shutil.copy2(stage, OUT)
    except PermissionError:
        sys.exit(f"STOP: {OUT.name} is open in Excel; close it and run again. Checked copy at {stage}")
    print(f"  wrote {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
