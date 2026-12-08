"""Build fuel_prices/fuel_shock_findings/UK_Fuel_Shock_Findings.xlsx: the findings from the fuel price tracker that are
NOT in fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx, as live formulas you can follow.

    uv run --with openpyxl --with pywin32 python scripts/build_fuel_findings_workbook.py [--check]

One tab per finding. Each tab: what it shows, then its inputs (blue on yellow, each with its
source) and numbered steps whose formulas use only those inputs or an earlier tab's step (named).
No separate inputs tab (user's preference: inputs sit with the step that uses them).

  Read_me          the headline of every tab, sources, caveats
  Per_person       the cost per person, a week, a day, a second
  Pump_prices      price now vs a year ago and before the shock, peak, what is in a litre
  Fill_up          a full tank, petrol and diesel, six tank sizes
  Per_vehicle      extra since 2 Mar by engine size (petrol and diesel cars) and van class
  Petrol_framings  why the average petrol car's figure is 108, and the bigger framings
  Types_of_car     nine DESNZ car segments: petrol, diesel and BEV
  Per_mile         pence per mile weekly since Jan 2025, home electricity (Ofgem cap), public charging
  Checks           every headline against the tracker (data/fuel_price_tracker/tracker_results.json)

--check recalculates in a separate hidden Excel (never the user's open one) and fails unless
every row on Checks agrees. Run build_fuel_price_tracker.py first (it writes the results file).
STANDALONE: DESNZ / HMRC / ONS / Ofgem / Zapmap / DESNZ GHG factors only, never Dataforce or
New AutoMotive.
"""
import datetime as dt
import json
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_fuel_price_tracker as B  # noqa: E402  loaders and constants (inputs only)

sys.stdout.reconfigure(encoding="utf-8")
ROOT = B.ROOT
OUT = ROOT / "fuel_prices/fuel_shock_findings/UK_Fuel_Shock_Findings.xlsx"
U_DESNZ = "DESNZ, Weekly road fuel prices (gov.uk), Monday prices"
U_GHG = "DESNZ, Greenhouse gas conversion factors 2026 (flat file, revised 31 Jul 2026)"
U_CPI = "ONS, CPI index D7BT (MM23)"
U_ONS_POP = "ONS, Provisional population estimate for the UK: mid-2025"
U_TRACKER = ("T&E fuel price tracker (scripts/build_fuel_price_tracker.py): same method as UK_Diesel_Premium.xlsx, "
             "which it matches to the penny")

# ---------------------------------------------------------------- styles
F_TITLE = Font(name="Calibri", size=16, bold=True, color="1C1C1C")
F_H = Font(name="Calibri", size=12, bold=True, color="59152C")
F_B = Font(name="Calibri", size=11)
F_BOLD = Font(name="Calibri", size=11, bold=True)
F_NOTE = Font(name="Calibri", size=10, italic=True, color="6B6464")
F_IN = Font(name="Calibri", size=11, color="1F3FBF")
F_HEAD = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FILL_IN = PatternFill("solid", fgColor="FFF6C9")
FILL_RES = PatternFill("solid", fgColor="E6F5EC")
FILL_HEAD = PatternFill("solid", fgColor="59152C")
FILL_CLAIM = PatternFill("solid", fgColor="F4EBE3")
THIN = Side(style="thin", color="D6CBC1")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
GBP0, GBP2, GBPM = '"£"#,##0', '"£"#,##0.00', '"£"#,##0.0"m"'
P1, P2, PCT, NUM0, NUM2, DATE = '0.0"p"', '0.00"p"', "0.0%", "#,##0", "0.00", "d mmm yyyy"


def serial(d):
    return d  # openpyxl writes real dates


class Tab:
    """A sheet written top to bottom: title, claim, inputs and numbered steps (B label, C value,
    D unit, E source / how)."""

    def __init__(self, wb, name, title, claim):
        self.ws = wb.create_sheet(name)
        self.name = name
        self.r = 1
        self.n = 0
        self.ref = {}
        ws = self.ws
        for col, w in zip("ABCDEFGHIJKLMNOPQ", (2, 46, 16, 14, 70, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14)):
            ws.column_dimensions[col].width = w
        ws.sheet_view.showGridLines = False
        self.cell("B1", title, F_TITLE)
        c = self.cell("B2", claim, F_B)
        c.fill, c.alignment = FILL_CLAIM, WRAP
        ws.merge_cells("B2:E2")
        ws.row_dimensions[2].height = max(30, 15 * (len(claim) // 120 + 1))
        self.r = 4

    def cell(self, addr, value, font=F_B, fmt=None):
        c = self.ws[addr]
        c.value = value
        c.font = font
        if fmt:
            c.number_format = fmt
        return c

    def x(self, key):  # a reference usable from other sheets
        return f"{self.name}!${self.ref[key][0]}${self.ref[key][1:]}"

    def h(self, text):
        self.r += 1
        self.cell(f"B{self.r}", text, F_H)
        self.r += 1

    def note(self, text, span="B{r}:E{r}"):
        c = self.cell(f"B{self.r}", text, F_NOTE)
        c.alignment = WRAP
        self.ws.merge_cells(span.format(r=self.r))
        self.ws.row_dimensions[self.r].height = max(15, 14 * (len(text) // 125 + 1))
        self.r += 1

    def inp(self, key, label, value, unit="", source="", fmt=None):
        self.cell(f"B{self.r}", label)
        c = self.cell(f"C{self.r}", value, F_IN, fmt)
        c.fill, c.border = FILL_IN, BOX
        self.cell(f"D{self.r}", unit, F_NOTE)
        s = self.cell(f"E{self.r}", source, F_NOTE)
        s.alignment = WRAP
        self.ref[key] = f"C{self.r}"
        self.r += 1
        return self.ref[key]

    def step(self, key, label, formula, unit="", how="", fmt=None, result=False):
        self.n += 1
        self.cell(f"B{self.r}", f"Step {self.n}. {label}", F_BOLD if result else F_B).alignment = WRAP
        c = self.cell(f"C{self.r}", formula, F_BOLD if result else F_B, fmt)
        c.border = BOX
        if result:
            c.fill = FILL_RES
        self.cell(f"D{self.r}", unit, F_NOTE)
        self.cell(f"E{self.r}", how, F_NOTE).alignment = WRAP
        self.ref[key] = f"C{self.r}"
        self.r += 1
        return self.ref[key]

    def table(self, cols, rows, start_col=2, key=None):
        """cols: [(header, width or None, fmt, is_input)]; rows: list of lists (values or formulas
        with {r} for the row number). Returns (first_row, last_row)."""
        r0 = self.r
        for j, (hd, w, fmt, _) in enumerate(cols):
            c = self.ws.cell(r0, start_col + j, hd)
            c.font, c.fill, c.alignment = F_HEAD, FILL_HEAD, Alignment(wrap_text=True, vertical="center")
        self.ws.row_dimensions[r0].height = 30
        for i, row in enumerate(rows):
            r = r0 + 1 + i
            for j, v in enumerate(row):
                hd, w, fmt, is_in = cols[j]
                val = v.format(r=r) if isinstance(v, str) and v.startswith("=") else v
                c = self.ws.cell(r, start_col + j, val)
                c.font = F_IN if is_in else F_B
                if is_in:
                    c.fill = FILL_IN
                c.border = BOX
                if fmt:
                    c.number_format = fmt
        self.r = r0 + 1 + len(rows) + 1
        if key:
            self.ref[key] = (r0 + 1, r0 + len(rows))
        return r0 + 1, r0 + len(rows)


def col(i):
    return get_column_letter(i)


# ================================================================ build
def build(path):
    res = json.loads(B.F_RESULTS.read_text())
    prices = B.load_prices()
    cpi, cpi_rel = B.load_cpi()
    per_km, per_litre = B.load_ghg()
    seg_kwh = B.load_bev_kwh(segments=True)
    avg_kwh = B.load_bev_kwh()
    latest = dt.date.fromisoformat(res["prices"]["latest"])
    yago = dt.date.fromisoformat(res["prices"]["year_ago"])
    pre = B.PRE_CRISIS_WEEK
    weeks = [dt.date.fromisoformat(w["week"]) for w in res["weeks"]]
    pk = {f: res["prices"]["peak"][f] for f in ("diesel", "petrol")}
    T = res["totals"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    readme = wb.create_sheet("Read_me")

    # ------------------------------------------------------------ Per_person
    t = Tab(wb, "Per_person", "The cost per person, a week, a day and a second",
            f"Road users paid {T['all']['total']/1000:.2f}bn pounds more for fuel from 2 March to "
            f"{dt.date.fromisoformat(res['window']['end_day']):%d %B %Y} than in the same weeks of 2025 (excluding duty and VAT, "
            "2026 prices). Shared across the UK population that is the figure below. Businesses pay part of the total (vans, HGVs, "
            "buses), so it is an average across the population, not what each person paid at the pump.")
    t.h("Inputs")
    t.inp("dt", "Extra spent on road diesel since 2 March", round(T["diesel"]["total"], 4), "£m", U_TRACKER + "; = UK_Diesel_Premium.xlsx Calc_Economy B10", GBPM)
    t.inp("de", "  of which on estimated fuel volumes", round(T["diesel"]["estimated"], 4), "£m", "Same; = UK_Diesel_Premium.xlsx Calc_Economy E15. HMRC volumes stop at 30 Jun 2026.", GBPM)
    t.inp("pt", "Extra spent on petrol since 2 March", round(T["petrol"]["total"], 4), "£m", U_TRACKER + "; = UK_Diesel_Premium.xlsx Calc_Economy H10", GBPM)
    t.inp("pe", "  of which on estimated fuel volumes", round(T["petrol"]["estimated"], 4), "£m", U_TRACKER + " (the old workbook does not split petrol)", GBPM)
    t.inp("days", "Days in the window", res["window"]["days"], "days", f"{res['window']['weeks']} weeks, w/c 2 Mar to w/c {latest:%d %b %Y}", NUM0)
    t.inp("pop", "UK population", B.POPULATION["value"], "people", U_ONS_POP + " (69.5 million, released 27 Nov 2025)", NUM0)
    t.h("Steps")
    t.step("all", "All road fuel", f"={t.ref['dt']}+{t.ref['pt']}", "£m", "diesel + petrol", GBPM)
    t.step("alle", "  of which estimated", f"={t.ref['de']}+{t.ref['pe']}", "£m", "", GBPM)
    t.step("share", "  estimated share", f"={t.ref['alle']}/{t.ref['all']}", "", "Quote any total with this part", PCT)
    t.step("pp", "Per person", f"={t.ref['all']}*1000000/{t.ref['pop']}", "£", "total x 1,000,000 / population", GBP2, True)
    t.step("ppm", "  per person, measured volumes only", f"=({t.ref['all']}-{t.ref['alle']})*1000000/{t.ref['pop']}", "£", "", GBP2)
    t.step("ppe", "  per person, estimated part", f"={t.ref['alle']}*1000000/{t.ref['pop']}", "£", "", GBP2)
    t.step("ppd", "  per person, diesel", f"={t.ref['dt']}*1000000/{t.ref['pop']}", "£", "", GBP2)
    t.step("ppp", "  per person, petrol", f"={t.ref['pt']}*1000000/{t.ref['pop']}", "£", "", GBP2)
    t.step("day", "A day, on average", f"={t.ref['all']}/{t.ref['days']}", "£m", "total / days", GBPM, True)
    t.step("week", "A week, on average", f"={t.ref['day']}*7", "£m", "", GBPM, True)
    t.step("sec", "A second, on average", f"={t.ref['day']}*1000000/86400", "£", "a day / 86,400 seconds", GBP0, True)
    t.step("ppday", "Per person, a day", f"={t.ref['pp']}/{t.ref['days']}*100", "pence", "", '0.0"p"')
    t.note("All of these averages include the estimated part (step 3). HMRC publishes July-December volumes around the end of January 2027.")
    PPx = t

    # ------------------------------------------------------------ Pump_prices
    t = Tab(wb, "Pump_prices", "Pump prices: now, a year ago, before the shock",
            "The weekly UK average pump price, and what is in a litre. Fuel duty has not changed, so the rise is the price of the "
            "fuel and the retail margin, plus the VAT charged on top (VAT is charged on duty too, so it is one-sixth of the pump price).")
    t.h("Inputs (DESNZ, pence per litre)")
    rows = []
    for lab, d in (("Before the shock", pre), ("A year ago", yago), ("Latest week", latest)):
        for f in ("petrol", "diesel"):
            p, du, v = prices[d][f]
            rows.append([f"{lab}, {f}", d, p, du, v, "=D{r}-D{r}/(1+F{r}/100)", "=D{r}/(1+F{r}/100)-E{r}"])
    a, b_ = t.table([("Week", None, None, False), ("Week commencing", None, DATE, True), ("Pump price p/L", None, NUM2, True),
                     ("Fuel duty p/L", None, NUM2, True), ("VAT %", None, "0", True), ("VAT p/L (formula)", None, NUM2, False),
                     ("Fuel and retail margin p/L (formula)", None, NUM2, False)], rows, key="pt")
    t.note(U_DESNZ + ". Columns G and H are formulas.")
    row = {(lab, f): a + i for i, (lab, f) in enumerate([(l_, f_) for l_ in ("pre", "yago", "now") for f_ in ("petrol", "diesel")])}
    t.inp("pkp", "Peak petrol price since 2 March", pk["petrol"][0], "p/L", f"DESNZ, week of {dt.date.fromisoformat(pk['petrol'][1]):%d %b %Y}", NUM2)
    t.inp("pkd", "Peak diesel price since 2 March", pk["diesel"][0], "p/L", f"DESNZ, week of {dt.date.fromisoformat(pk['diesel'][1]):%d %b %Y}", NUM2)
    t.h("Steps")
    for f in ("petrol", "diesel"):
        F = f.capitalize()
        t.step(f"{f}_dy", f"{F}: rise on a year ago", f"=D{row[('now', f)]}-D{row[('yago', f)]}", "p/L", "latest minus a year ago", P1, True)
        t.step(f"{f}_dyp", f"{F}: rise on a year ago, %", f"=D{row[('now', f)]}/D{row[('yago', f)]}-1", "", "", PCT)
        t.step(f"{f}_dp", f"{F}: rise since before the shock", f"=D{row[('now', f)]}-D{row[('pre', f)]}", "p/L", "latest minus w/c 23 Feb 2026", P1)
        t.step(f"{f}_dm", f"{F}: rise in fuel and retail margin on a year ago", f"=H{row[('now', f)]}-H{row[('yago', f)]}", "p/L", "", P1)
        t.step(f"{f}_dv", f"{F}: rise in VAT on a year ago", f"=G{row[('now', f)]}-G{row[('yago', f)]}", "p/L", "", P1)
    PRx, PRrow = t, row

    # ------------------------------------------------------------ Fill_up
    t = Tab(wb, "Fill_up", "Filling up: petrol and diesel, six tank sizes",
            "The cost of a full tank at the latest pump price, against the same week a year earlier and the week before the shock. "
            "Prices as paid at the pump (duty and VAT included), not adjusted for inflation. The old workbook has the 50-litre diesel "
            "fill only, in inflation-adjusted terms.")
    t.h("Inputs: pump prices (from Pump_prices)")
    pp = {}
    for f in ("petrol", "diesel"):
        for lab in ("now", "yago", "pre"):
            pp[(f, lab)] = f"Pump_prices!$D${PRrow[(lab, f)]}"
    t.note("Prices are read from the Pump_prices table (DESNZ).")
    t.h("Inputs: tanks (manufacturer and specification pages, one example model per size)")
    rows = []
    for lab, litres, fuels, ex in B.TANK_EXAMPLES:
        for f in fuels:
            rows.append([lab, f, litres, ex, f"=ROUND(D{{r}}*{pp[(f, 'yago')]}/100,2)", f"=ROUND(D{{r}}*{pp[(f, 'now')]}/100,2)",
                         "=G{r}-F{r}", f"=ROUND(D{{r}}*{pp[(f, 'pre')]}/100,2)", "=G{r}-I{r}"])
    a, b_ = t.table([("Vehicle", None, None, True), ("Fuel", None, None, True), ("Tank, litres", None, NUM0, True), ("Example", None, None, True),
                     ("A year ago £", None, GBP2, False), ("Now £", None, GBP2, False), ("Extra on a year ago £", None, GBP2, False),
                     ("Before the shock £", None, GBP2, False), ("Extra since before the shock £", None, GBP2, False)], rows, key="fills")
    t.ws.column_dimensions["E"].width = 30
    t.note("Columns F-J are formulas: litres x pump price / 100, rounded to the penny. VAT-registered businesses reclaim the VAT on vans.")
    FUx = t

    # ------------------------------------------------------------ Per_vehicle (weekly price table + sizes)
    t = Tab(wb, "Per_vehicle", "Extra fuel cost per vehicle since 2 March, by size",
            "Litres a week x the extra price each week (this year's pump price minus the same week of 2025 in 2026 prices), summed "
            "since 2 March. Pump prices only, so none of this rests on estimated fuel volumes. The old workbook has the average van "
            "and an average diesel car; this adds petrol cars and every engine size and van class.")
    t.h("Inputs: CPI (to put 2025 prices in 2026 money)")
    cpm = sorted(m for m in cpi if dt.date(2025, 3, 1) <= m)
    ca, cb = t.table([("Month", None, "mmm yyyy", True), ("CPI index", None, "0.0", True)], [[m, cpi[m]] for m in cpm], key="cpi")
    t.note(f"{U_CPI}, release {cpi_rel}. A week's ratio = CPI of its month / CPI 12 months earlier; months not yet published use the "
           "latest 12-month ratio (step 1).")
    CPI_M, CPI_V = f"$B${ca}:$B${cb}", f"$C${ca}:$C${cb}"
    t.h("Steps")
    t.step("cpifb", "Latest 12-month CPI ratio (for months not yet published)",
           f"=INDEX({CPI_V},MATCH(MAX({CPI_M}),{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(MAX({CPI_M}),-12),{CPI_M},0))", "", "", "0.0000")
    t.inp("vat", "VAT on road fuel", 20, "%", "DESNZ: 20% in every week of the window", "0")
    t.h("Weekly table: inputs (DESNZ pump prices) and formulas")
    rows = []
    for w in weeks:
        b = w - dt.timedelta(days=364)
        rows.append([w, "=B{r}-364", prices[w]["petrol"][0], prices[b]["petrol"][0], prices[w]["diesel"][0], prices[b]["diesel"][0],
                     f"=IFERROR(INDEX({CPI_V},MATCH(DATE(YEAR(B{{r}}),MONTH(B{{r}}),1),{CPI_M},0))/INDEX({CPI_V},MATCH(EDATE(DATE(YEAR(B{{r}}),MONTH(B{{r}}),1),-12),{CPI_M},0)),{t.ref['cpifb']})",
                     "=D{r}-E{r}*H{r}", "=F{r}-G{r}*H{r}",
                     f"=F{{r}}/(1+{t.ref['vat']}/100)-G{{r}}/(1+{t.ref['vat']}/100)*H{{r}}", "=D{r}-E{r}"])
    wa, wb_ = t.table([("Week commencing", None, DATE, True), ("Same week 2025", None, DATE, False), ("Petrol pump p/L", None, NUM2, True),
                       ("Petrol pump 2025 p/L", None, NUM2, True), ("Diesel pump p/L", None, NUM2, True), ("Diesel pump 2025 p/L", None, NUM2, True),
                       ("CPI ratio", None, "0.0000", False), ("Petrol extra p/L (2026 prices)", None, NUM2, False),
                       ("Diesel extra p/L (2026 prices)", None, NUM2, False), ("Diesel extra p/L excl. VAT (vans)", None, NUM2, False),
                       ("Petrol extra p/L, not inflation-adjusted", None, NUM2, False)], rows, key="weeks")
    for c_ in "FGHIJKL":
        t.ws.column_dimensions[c_].width = 15
    t.step("nw", "Weeks since 2 March", f"=COUNT(B{wa}:B{wb_})", "weeks", "", NUM0)
    t.step("sp", "Petrol: extra p/L, summed over the weeks", f"=SUM(I{wa}:I{wb_})", "p", "", NUM2)
    t.step("sd", "Diesel: extra p/L, summed over the weeks", f"=SUM(J{wa}:J{wb_})", "p", "", NUM2)
    t.step("sv", "Diesel excl. VAT (vans): extra p/L, summed", f"=SUM(K{wa}:K{wb_})", "p", "", NUM2)
    t.step("spn", "Petrol, not inflation-adjusted: extra p/L, summed", f"=SUM(L{wa}:L{wb_})", "p", "", NUM2)
    t.h("Inputs: distance and fuel use")
    t.inp("km", "Distance a car drives", B.CAR_KM, "km a year", "T&E's EU assumption (A continent squeezed)", NUM0)
    t.inp("vmi", "Van traffic, GB, 2025", B.VAN_MILES_BN, "bn veh-miles", "DfT Road traffic estimates 2025, by vehicle type", "0.0")
    t.inp("vst", "Licensed vans (LGVs), UK, end 2025", B.VAN_STOCK_M, "million", "DfT Vehicle licensing statistics, VEH1103a", "0.00")
    t.step("vkm", "Distance a van drives", f"={t.ref['vmi']}/{t.ref['vst']}*1000*1.609344", "km a year", "traffic / vans, miles to km", NUM0)
    t.inp("klp", "Petrol: kg CO2e per litre", per_litre["petrol"], "kg/L", U_GHG + ": Fuels > Petrol (average biofuel blend)", "0.00000")
    t.inp("kld", "Diesel: kg CO2e per litre", per_litre["diesel"], "kg/L", U_GHG + ": Fuels > Diesel (average biofuel blend)", "0.00000")
    t.h("Per vehicle (kg CO2e per km is the input; litres per 100 km = per km / per litre x 100)")
    rows = []
    for l2, l3, label, size, common, fuel in B.SIZES:
        van = l2 == "Vans"
        kl = t.ref["kld"] if fuel == "diesel" else t.ref["klp"]
        km = t.ref["vkm"] if van else t.ref["km"]
        s = t.ref["sv"] if van else (t.ref["sd"] if fuel == "diesel" else t.ref["sp"])
        rows.append([label, fuel, size, per_km[(l2, l3, fuel)], f"=E{{r}}/{kl}*100", f"={km}",
                     f"=G{{r}}*7/365*F{{r}}/100*{s}/100", f"=H{{r}}/{t.ref['nw']}", "excl. VAT" if van else "incl. VAT"])
    sa, sb = t.table([("Vehicle", None, None, False), ("Fuel", None, None, False), ("Size", None, None, False),
                      ("kg CO2e per km", None, "0.00000", True), ("L/100 km", None, NUM2, False), ("km a year", None, NUM0, False),
                      ("Extra since 2 March £", None, GBP2, False), ("Per week £", None, GBP2, False), ("Price basis", None, None, False)],
                     rows, key="sizes")
    t.note(U_GHG + ": Passenger vehicles > Cars (by size) and Delivery vehicles > Vans. Car sizes by engine size, van classes by weight.")
    size_row = {(s[2], s[5]): sa + i for i, s in enumerate(B.SIZES)}
    PVx = t

    # ------------------------------------------------------------ Petrol_framings
    t = Tab(wb, "Petrol_framings", "The average petrol car: why 108 pounds, and the bigger framings",
            "The tracker's 108 pounds is the careful backward-looking figure: since 2 March, inflation-adjusted, 10,000 km a year. It is "
            "low because the price rose slowly (petrol was cheaper than a year before in early March), because inflation is taken out, "
            "and because 10,000 km is about 6,200 miles. All framings below use pump prices only.")
    r_av = size_row[("Average petrol car", "petrol")]
    t.h("Inputs (from earlier tabs)")
    t.note(f"Average petrol car's fuel use: Per_vehicle!F{r_av}. Weekly sums: Per_vehicle steps. Pump prices: Pump_prices table.")
    l100 = f"Per_vehicle!$F${r_av}"
    t.inp("mi1", "Miles a year, framing A", 7000, "miles", "Illustration", NUM0)
    t.inp("mi2", "Miles a year, framing B", 10000, "miles", "Illustration", NUM0)
    t.inp("mi3", "Miles a year, framing C", 12000, "miles", "Illustration", NUM0)
    t.h("Steps")
    t.step("lw", "Litres a week at 10,000 km a year", f"={PVx.x('km')}*7/365*{l100}/100", "litres", "", "0.00")
    t.step("avg", "Average extra a litre since 2 March, inflation-adjusted", f"={PVx.x('sp')}/{PVx.x('nw')}", "p/L", "", P1)
    t.step("avgn", "Average extra a litre since 2 March, not adjusted", f"={PVx.x('spn')}/{PVx.x('nw')}", "p/L", "", P1)
    t.step("c108", "Since 2 March, inflation-adjusted (the tracker's figure)", f"={t.ref['lw']}*{PVx.x('sp')}/100", "£", "litres a week x summed extra", GBP2, True)
    t.step("cnom", "Since 2 March, not inflation-adjusted", f"={t.ref['lw']}*{PVx.x('spn')}/100", "£", "", GBP2, True)
    gap = f"(Pump_prices!$D${PRrow[('now', 'petrol')]}-Pump_prices!$D${PRrow[('yago', 'petrol')]})"
    t.step("gap", "Today's gap on a year ago", f"={gap}", "p/L", "latest week minus the same week of 2025", P1)
    t.step("y10k", "A year of petrol at today's gap, 10,000 km", f"={PVx.x('km')}*{l100}/100*{t.ref['gap']}/100", "£", "", GBP0, True)
    for k, nm in (("mi1", "A"), ("mi2", "B"), ("mi3", "C")):
        t.step(f"y{k}", f"A year of petrol at today's gap, framing {nm} miles (input above)", f"={t.ref[k]}*1.609344*{l100}/100*{t.ref['gap']}/100", "£",
               "miles x 1.609344 = km", GBP0, True)
    t.step("n10", "Since 2 March, not adjusted, at framing B miles",
           f"={t.ref['mi2']}*1.609344*7/365*{l100}/100*{PVx.x('spn')}/100", "£", "", GBP0)
    PFx = t

    # ------------------------------------------------------------ Per_mile (+ electricity)
    t = Tab(wb, "Per_mile", "Cost per mile: petrol, diesel and a BEV, and the price of electricity",
            "An average car's fuel or electricity cost per mile, each week since January 2025, at that week's pump price and, for a "
            "BEV charged at home, the Ofgem price cap in force. Not inflation-adjusted. Standing charges left out. Public charging is "
            "a single monthly reading (Zapmap), shown for reference: rapid charging costs more per mile than petrol.")
    t.h("Inputs: Ofgem price cap (GB average electricity unit rate, Direct Debit, as households pay it)")
    rows = [[dt.date.fromisoformat(c[0]), c[1], c[2], "=C{r}/(1+D{r}/100)", "=C{r}-E{r}", c[3]] for c in B.OFGEM_CAPS]
    oa, ob = t.table([("Cap from", None, DATE, True), ("p/kWh as paid", None, NUM2, True), ("VAT %", None, "0", True),
                      ("p/kWh before VAT", None, NUM2, False), ("VAT p/kWh", None, NUM2, False), ("Source (ofgem.gov.uk)", None, None, True)],
                     rows, key="caps")
    t.ws.column_dimensions["G"].width = 15
    t.note("VAT was removed from electricity from 1 Oct 2026 to 31 Mar 2027. Every rate checked on ofgem.gov.uk on 4 Nov 2026.")
    CAP_S, CAP_R = f"$B${oa}:$B${ob}", f"$C${oa}:$C${ob}"
    t.h("Inputs: an average car (DESNZ 2026 GHG factors) and public charging")
    t.inp("kp", "Average petrol car, kg CO2e per km", per_km[("Cars (by size)", "Average car", "petrol")], "kg/km", U_GHG, "0.00000")
    t.inp("kd", "Average diesel car, kg CO2e per km", per_km[("Cars (by size)", "Average car", "diesel")], "kg/km", U_GHG, "0.00000")
    t.inp("kwh", "Average BEV car, kWh per km", avg_kwh, "kWh/km", U_GHG + ": SECR kWh UK electricity for EVs, Average car, BEV", "0.00000")
    t.inp("zs", "Public slow and fast chargers, PAYG", B.PUBLIC_CHARGING["slow_fast"], "p/kWh",
          f"Zapmap Charging Price Index, {dt.date.fromisoformat(B.PUBLIC_CHARGING['month']):%B %Y} (updated by hand)", "0")
    t.inp("zr", "Public rapid and ultra-rapid chargers, PAYG", B.PUBLIC_CHARGING["rapid"], "p/kWh", "Same", "0")
    t.h("Steps")
    t.step("lp", "Average petrol car, litres per 100 km", f"={t.ref['kp']}/{PVx.x('klp')}*100", "L/100km", "", NUM2)
    t.step("ld", "Average diesel car, litres per 100 km", f"={t.ref['kd']}/{PVx.x('kld')}*100", "L/100km", "", NUM2)
    t.h("Weekly table (pump prices are inputs; the rest are formulas)")
    wk = sorted(d for d in prices if dt.date(2025, 1, 6) <= d <= latest)
    rows = [[d, prices[d]["petrol"][0], prices[d]["diesel"][0], f"=INDEX({CAP_R},MATCH(B{{r}},{CAP_S},1))",
             f"={t.ref['lp']}/100*1.609344*C{{r}}", f"={t.ref['ld']}/100*1.609344*D{{r}}", f"={t.ref['kwh']}*1.609344*E{{r}}"] for d in wk]
    ma, mb = t.table([("Week commencing", None, DATE, True), ("Petrol pump p/L", None, NUM2, True), ("Diesel pump p/L", None, NUM2, True),
                      ("Electricity p/kWh (cap)", None, NUM2, False), ("Petrol car p/mile", None, NUM2, False),
                      ("Diesel car p/mile", None, NUM2, False), ("BEV at home p/mile", None, NUM2, False)], rows, key="mile")
    t.h("Results: now and a year ago")
    W_, now_r = f"$B${ma}:$B${mb}", mb
    ya = f"MATCH(B{now_r}-364,{W_},0)"
    for k, colx, lab in (("petrol", "F", "Petrol car"), ("diesel", "G", "Diesel car"), ("bev", "H", "BEV charged at home")):
        t.step(f"{k}_now", f"{lab}, pence per mile, latest week", f"={colx}{now_r}", "p/mile", "", P1, True)
        t.step(f"{k}_ya", f"{lab}, pence per mile, a year earlier", f"=INDEX(${colx}${ma}:${colx}${mb},{ya})", "p/mile", "", P1)
        t.step(f"{k}_ch", f"{lab}, change", f"={t.ref[k + '_now']}-{t.ref[k + '_ya']}", "p/mile", "", P1)
    t.step("bsf", "BEV, public slow or fast charger", f"={t.ref['kwh']}*1.609344*{t.ref['zs']}", "p/mile", "", P1)
    t.step("brp", "BEV, public rapid charger", f"={t.ref['kwh']}*1.609344*{t.ref['zr']}", "p/mile", "more than petrol", P1)
    t.step("enow", "Electricity before VAT, latest quarter", f"=INDEX($E${oa}:$E${ob},MATCH(B{now_r},{CAP_S},1))", "p/kWh", "", NUM2)
    t.step("eya", "Electricity before VAT, a year earlier", f"=INDEX($E${oa}:$E${ob},MATCH(B{now_r}-364,{CAP_S},1))", "p/kWh", "", NUM2)
    t.step("eup", "Electricity before VAT, change on a year ago", f"={t.ref['enow']}/{t.ref['eya']}-1", "", "flat as paid only because VAT came off", PCT, True)
    t.step("ycp", "A year of petrol, average car, 10,000 km, at today's price",
           f"={PVx.x('km')}*{t.ref['lp']}/100*C{now_r}/100", "£", "", GBP0, True)
    t.step("ycpa", "  the same at a year-ago price", f"={PVx.x('km')}*{t.ref['lp']}/100*INDEX($C${ma}:$C${mb},{ya})/100", "£", "", GBP0)
    t.step("ycb", "A year of electricity, average BEV at home, 10,000 km",
           f"={PVx.x('km')}*{t.ref['kwh']}*E{now_r}/100", "£", "", GBP0, True)
    t.step("ysave", "  the BEV's saving on petrol, a year", f"={t.ref['ycp']}-{t.ref['ycb']}", "£", "", GBP0, True)
    PMx, PM_now, PM_rng = t, now_r, (ma, mb)

    # ------------------------------------------------------------ Types_of_car
    t = Tab(wb, "Types_of_car", "Nine types of car: petrol, diesel and the same car as a BEV",
            "DESNZ 2026 GHG conversion factors by market segment (SMMT segments) give petrol, diesel and BEV figures for every type, "
            "so the comparison uses one government source. Each car drives 10,000 km a year. Example models are illustrations only.")
    t.h("Inputs (from earlier tabs)")
    t.note("kg CO2e per litre: Per_vehicle; summed weekly extra: Per_vehicle steps; pump prices: Pump_prices; electricity: Per_mile table.")
    pn, pya = f"Pump_prices!$D${PRrow[('now', 'petrol')]}", f"Pump_prices!$D${PRrow[('yago', 'petrol')]}"
    dn, dya = f"Pump_prices!$D${PRrow[('now', 'diesel')]}", f"Pump_prices!$D${PRrow[('yago', 'diesel')]}"
    en = f"Per_mile!$E${PM_now}"
    eya = f"INDEX(Per_mile!$E${PM_rng[0]}:$E${PM_rng[1]},MATCH(Per_mile!$B${PM_now}-364,Per_mile!$B${PM_rng[0]}:$B${PM_rng[1]},0))"
    km, kl_p, kl_d = PVx.x("km"), PVx.x("klp"), PVx.x("kld")
    rows = []
    for key, label, ex, icon in B.SEGMENTS:
        rows.append([label, ex, key, per_km[(B.SEG_L2, key, "petrol")], per_km[(B.SEG_L2, key, "diesel")], seg_kwh[key],
                     f"=E{{r}}/{kl_p}*100", f"={km}*7/365*H{{r}}/100*{PVx.x('sp')}/100", f"={km}*H{{r}}/100*{pn}/100",
                     f"={km}*H{{r}}/100*{pya}/100", f"=H{{r}}/100*1.609344*{pn}",
                     f"=F{{r}}/{kl_d}*100", f"={km}*7/365*M{{r}}/100*{PVx.x('sd')}/100", f"={km}*M{{r}}/100*{dn}/100",
                     f"=M{{r}}/100*1.609344*{dn}",
                     f"=G{{r}}*1.609344*{en}", f"=G{{r}}*1.609344*{eya}", f"={km}*G{{r}}*{en}/100", "=J{r}-S{r}", "=O{r}-S{r}"])
    cols = [("Type of car", None, None, False), ("e.g.", None, None, False), ("DESNZ segment", None, None, False),
            ("Petrol kg CO2e/km", None, "0.00000", True), ("Diesel kg CO2e/km", None, "0.00000", True), ("BEV kWh/km", None, "0.00000", True),
            ("Petrol L/100km", None, NUM2, False), ("Petrol: extra since 2 Mar £", None, GBP0, False), ("Petrol: a year now £", None, GBP0, False),
            ("Petrol: a year, last year's price £", None, GBP0, False), ("Petrol p/mile now", None, NUM2, False),
            ("Diesel L/100km", None, NUM2, False), ("Diesel: extra since 2 Mar £", None, GBP0, False), ("Diesel: a year now £", None, GBP0, False),
            ("Diesel p/mile now", None, NUM2, False), ("BEV at home p/mile now", None, NUM2, False), ("BEV at home p/mile a year ago", None, NUM2, False),
            ("BEV: a year of electricity £", None, GBP0, False), ("BEV saves vs petrol, a year £", None, GBP0, False),
            ("BEV saves vs diesel, a year £", None, GBP0, False)]
    ta, tb = t.table(cols, rows, key="segs")
    t.ws.column_dimensions["C"].width = 28
    t.ws.column_dimensions["E"].width = 14
    for j in range(6, 23):
        t.ws.column_dimensions[col(j)].width = 14
    t.note("Columns H-U are formulas. A year = 10,000 km at the latest week's pump price (or the Ofgem cap for the BEV), not "
           "inflation-adjusted. Extra since 2 March compares each week with the same week of 2025 in 2026 prices.")
    TCx, TC_rows = t, (ta, tb)

    # ------------------------------------------------------------ Checks
    t = Tab(wb, "Checks", "Checks: every headline against the tracker",
            "Expected values are the tracker's own results (data/fuel_price_tracker/tracker_results.json), calculated in Python by a "
            "separate route. Every row must say OK after Excel recalculates.")
    rr = res["running"]
    seg = {s["key"]: s for s in res["segments"]}
    checks = [("Per person £", PPx.x("pp"), res["per_person"]["total"], 1e-6),
              ("Per person, measured £", PPx.x("ppm"), res["per_person"]["measured"], 1e-6),
              ("A day £m", PPx.x("day"), T["all"]["per_day"], 1e-6),
              ("Peak petrol p", PRx.x("pkp"), pk["petrol"][0], 1e-9),
              ("Petrol now p/mile", PMx.x("petrol_now"), rr["now"]["petrol"], 1e-9),
              ("Petrol a year ago p/mile", PMx.x("petrol_ya"), rr["year_ago"]["petrol"], 1e-9),
              ("Diesel now p/mile", PMx.x("diesel_now"), rr["now"]["diesel"], 1e-9),
              ("BEV at home now p/mile", PMx.x("bev_now"), rr["now"]["bev_home"], 1e-9),
              ("BEV at home a year ago p/mile", PMx.x("bev_ya"), rr["year_ago"]["bev_home"], 1e-9),
              ("BEV public rapid p/mile", PMx.x("brp"), rr["now"]["bev_rapid"], 1e-9),
              ("Petrol framing: since March, adjusted £", PFx.x("c108"), next(s for s in res["sizes"] if s["label"] == "Average petrol car")["gbp"], 1e-9)]
    for i, s in enumerate(res["sizes"]):
        checks.append((f"Per vehicle: {s['label']} ({s['fuel']}) £", f"Per_vehicle!$H${PVx.ref['sizes'][0] + i}", s["gbp"], 1e-9))
    for i, f in enumerate(r for r in res["fills"]):
        checks.append((f"Fill: {f['label']} {f['fuel']}, now £", f"Fill_up!$G${FUx.ref['fills'][0] + i}", f["now"], 1e-9))
        checks.append((f"Fill: {f['label']} {f['fuel']}, extra £", f"Fill_up!$H${FUx.ref['fills'][0] + i}", f["extra_year"], 1e-6))
    for i, (key, *_r) in enumerate(B.SEGMENTS):
        r_ = TC_rows[0] + i
        s = seg[key]
        checks += [(f"Type: {s['label']}, petrol extra since March £", f"Types_of_car!$I${r_}", s["petrol"]["gbp"], 1e-9),
                   (f"Type: {s['label']}, petrol a year now £", f"Types_of_car!$J${r_}", s["petrol"]["year_now"], 1e-9),
                   (f"Type: {s['label']}, diesel extra since March £", f"Types_of_car!$N${r_}", s["diesel"]["gbp"], 1e-9),
                   (f"Type: {s['label']}, BEV p/mile now", f"Types_of_car!$Q${r_}", s["bev"]["ppm_now"], 1e-9),
                   (f"Type: {s['label']}, BEV a year £", f"Types_of_car!$S${r_}", s["bev"]["year_now"], 1e-9)]
    rows = [[lab, f"={ref}", exp, "=C{r}-D{r}", f'=IF(ABS(C{{r}}-D{{r}})<={tol}*MAX(1,ABS(D{{r}})),"OK","CHECK")']
            for lab, ref, exp, tol in checks]
    ka, kb = t.table([("Check", None, None, False), ("Workbook", None, "#,##0.0000", False), ("Tracker", None, "#,##0.0000", True),
                      ("Difference", None, "0.000000", False), ("Result", None, None, False)], rows, key="checks")
    t.ws.column_dimensions["B"].width = 52
    t.step("nok", "Checks that agree", f'=COUNTIF(F{ka}:F{kb},"OK")', f"of {len(rows)}", "", NUM0, True)
    CKx, n_checks = t, len(rows)

    # ------------------------------------------------------------ Read_me
    ws = readme
    ws.sheet_view.showGridLines = False
    for c_, w in zip("ABCDE", (2, 34, 18, 86, 4)):
        ws.column_dimensions[c_].width = w
    ws["B1"].value, ws["B1"].font = "UK fuel shock: findings beyond the diesel premium workbook", F_TITLE
    intro = (f"Companion to fuel_prices/diesel_premium/UK_Diesel_Premium.xlsx (cost to the UK economy, by vehicle type, the average van and diesel car). "
             f"This workbook holds what the T&E fuel price tracker added since: per person, both fuels at the pump, petrol cars, every "
             f"engine size, nine types of car, cost per mile and the price of electricity. Window: w/c 2 Mar to w/c {latest:%d %b %Y}. "
             "Every number is a live formula on the tab shown; inputs are blue on yellow, each with its source.")
    ws["B2"].value, ws["B2"].font, ws["B2"].alignment, ws["B2"].fill = intro, F_B, WRAP, FILL_CLAIM
    ws.merge_cells("B2:D2")
    ws.row_dimensions[2].height = 62
    hdr = 4
    for j, h_ in enumerate(("Finding", "Figure", "What it is (tab)")):
        c = ws.cell(hdr, 2 + j, h_)
        c.font, c.fill = F_HEAD, FILL_HEAD
    lines = [
        ("Per person", f"={PPx.x('pp')}", GBP0, "Extra paid for road fuel since 2 March per person in the UK, incl. the estimated part (Per_person)"),
        ("  measured volumes only", f"={PPx.x('ppm')}", GBP0, "Per person on HMRC-measured volumes (to 30 Jun 2026) (Per_person)"),
        ("A week / a day / a second", f'=TEXT({PPx.x("week")},"£#,##0")&"m / £"&TEXT({PPx.x("day")},"0")&"m / £"&TEXT({PPx.x("sec")},"#,##0")', None,
         "Averages of the total over the window (Per_person)"),
        ("Petrol, rise on a year ago", f"={PRx.x('petrol_dy')}", P1, "Pump price, latest week vs the same week of 2025 (Pump_prices)"),
        ("Diesel, rise on a year ago", f"={PRx.x('diesel_dy')}", P1, "(Pump_prices)"),
        ("50-litre petrol tank, extra", f"=Fill_up!$H${FUx.ref['fills'][0] + 3}", GBP2, "On a year ago, at the pump (Fill_up)"),
        ("Average petrol car since March", f"={PFx.x('c108')}", GBP0, "10,000 km a year, inflation-adjusted (Per_vehicle, Petrol_framings)"),
        ("Average petrol car, a year at today's gap", f"={PFx.x('y10k')}", GBP0, "10,000 km at today's price gap on a year ago (Petrol_framings)"),
        ("Petrol / BEV at home, per mile", f'=TEXT({PMx.x("petrol_now")},"0.0")&"p / "&TEXT({PMx.x("bev_now")},"0.0")&"p"', None,
         "Average car, latest week; BEV on the Ofgem cap (Per_mile)"),
        ("A year: petrol vs BEV at home", f'="£"&TEXT({PMx.x("ycp")},"#,##0")&" vs £"&TEXT({PMx.x("ycb")},"#,##0")', None,
         "Average car, 10,000 km, today's prices (Per_mile)"),
        ("Electricity before VAT, on a year ago", f"={PMx.x('eup')}", PCT, "Flat as paid only because VAT came off on 1 Oct 2026 (Per_mile)"),
        ("Family hatchback, petrol a year now", f"=Types_of_car!$J${TC_rows[0] + 2}", GBP0, "vs the same car as a BEV at home (Types_of_car)"),
        ("Checks", f'={CKx.x("nok")}&" of {n_checks} agree with the tracker"', None, "(Checks)"),
    ]
    for i, (lab, fml, fmt, what) in enumerate(lines):
        r = hdr + 1 + i
        ws.cell(r, 2, lab).font = F_BOLD if not lab.startswith("  ") else F_B
        c = ws.cell(r, 3, fml)
        c.font, c.fill, c.border = F_BOLD, FILL_RES, BOX
        if fmt:
            c.number_format = fmt
        ws.cell(r, 4, what).font = F_NOTE
    r = hdr + len(lines) + 2
    for text in [
        "Caveats",
        f"* {T['all']['est_share']:.0%} of the money total rests on ESTIMATED fuel volumes (HMRC stops at June 2026; T&E method). The per-person and "
        "a-week/a-day/a-second figures carry the same estimate. The per-fill, per-vehicle, per-mile and type-of-car figures use pump prices only.",
        "* Per person is an average across the population, not what each person paid: businesses pay part of the total.",
        "* Per vehicle, per mile and types of car rest on stated distance (10,000 km a year for cars) and DESNZ real-world fuel use.",
        "* The BEV is charged at home on the Ofgem price cap; cheaper overnight tariffs cost less, public rapid charging more.",
        "* Not to be combined with Dataforce or New AutoMotive registration figures.",
        "Build: scripts/build_fuel_findings_workbook.py --check (after build_fuel_price_tracker.py). Sources: DESNZ weekly road fuel prices; "
        "HMRC Hydrocarbon Oils Bulletin; DESNZ DUKES; ONS CPI and population; DESNZ GHG conversion factors 2026; Ofgem price cap; Zapmap; DfT.",
    ]:
        c = ws.cell(r, 2, text)
        c.font = F_H if text == "Caveats" else F_NOTE
        c.alignment = WRAP
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws.row_dimensions[r].height = 15 if text == "Caveats" else 30
        r += 1
    for ws_ in wb.worksheets:
        ws_.sheet_properties.tabColor = {"Read_me": "59152C", "Checks": "039961"}.get(ws_.title, "75A1F4")
    wb.save(path)
    return n_checks


def recalc_and_check(path):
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
    g = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ck = g["Checks"]
    bad, n = [], 0
    for row in ck.iter_rows(min_row=1, values_only=True):
        if row[5] in ("OK", "CHECK"):
            n += 1
            if row[5] != "OK":
                bad.append(f"{row[1]}: {row[2]} vs {row[3]}")
    errs = [f"{ws.title}!{c.coordinate}" for ws in g.worksheets for r_ in ws.iter_rows() for c in r_
            if isinstance(c.value, str) and c.value.startswith("#")]
    return n, bad, errs


def main():
    stage = Path(tempfile.mkdtemp()) / OUT.name
    n = build(stage)
    print(f"  built {n} checks into {stage.name}")
    if "--check" in sys.argv:
        got, bad, errs = recalc_and_check(stage)
        print(f"  Excel recalculated: {got - len(bad)}/{got} checks agree with the tracker; formula errors: {len(errs)}")
        for b in bad[:10]:
            print("   CHECK", b)
        for e in errs[:10]:
            print("   ERROR", e)
        if bad or errs or got != n:
            sys.exit(f"STOP: not copied to {OUT}")
    try:
        shutil.copy2(stage, OUT)
    except PermissionError:
        sys.exit(f"STOP: {OUT.name} is open (probably in Excel); close it and run again. Checked copy left at {stage}")
    print(f"  wrote {OUT.relative_to(ROOT)}")


if __name__ == "__main__":
    main()
