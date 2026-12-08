"""Independent checks of the UK fuel price tracker.

    uv run --with openpyxl python scripts/check_fuel_price_tracker.py

Exit code 0 = every check passed (the scheduled update republishes only then).

A  Same method as UK_Diesel_Premium.xlsx: on the workbook's own inputs
   (data/diesel_premium/, window to w/c 14 Sep 2026) the tracker's compute()
   reproduces the workbook's cached results, and the stdlib loaders read the same
   prices and HMRC volumes the workbook holds.
B  Independent re-derivation: a separate day-by-day calculation written here
   (no code shared with compute()) gives the same totals, estimated parts and
   per-vehicle figures as tracker_results.json, and the same as the workbook.
C  Source sanity: VAT, duty, HMRC annual volume, DUKES road shares, staleness.
D  The published page: embedded figures equal the results file, title, T&E palette,
   house wording.
E  Stress tests: additivity, window ends, the post-March-2027 baseline rule, a
   synthetic new HMRC month, a duty change.
F  The Netlify function's JavaScript copy (netlify/lib/core.mjs), run with node on
   the same files, equals the Python on every field (needs node).
G  Per person, electricity price, cost per mile and the nine types of car, re-derived here by other routes
   (mpg in UK gallons; the cap looked up by calendar quarter), plus the hand-kept
   inputs' continuity and the stale-cap warning.
"""
import copy
import csv
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent))
import build_fuel_price_tracker as B  # loaders, parameters and compute(); the re-derivation below is separate

sys.stdout.reconfigure(encoding="utf-8")
ROOT = B.ROOT
WB = ROOT / "fuel_prices/diesel_premium/_frozen" / "UK_Diesel_Premium_2026-09-14.xlsx"   # frozen Sep version (the live workbook is extended weekly)
SIZE_CSV = ROOT / "fuel_prices/diesel_premium" / "FL_Diesel_Premium_By_Size.csv"
PALETTE = {"#75a1f4", "#ff8754", "#c2447a", "#039961", "#b4d8f4", "#034538", "#73d68a", "#f0dccd", "#4d45ff"}
fails = warns = n = 0


def check(label, ok, detail=""):
    global fails, n
    n += 1
    print(f"  [{'ok' if ok else 'FAIL'}] {label}{'  ' + detail if detail else ''}")
    fails += 0 if ok else 1


def warn(label):
    global warns
    warns += 1
    print(f"  [warn] {label}")


def close(a, b, tol=1e-6):
    return abs(a - b) <= tol * max(1.0, abs(b))


# ================================================================ independent day-level re-derivation
def rederive(prices, hmrc, cpi, share, per_km, per_litre, start, end):
    """Day by day: each day's road litres = its month's volume x road share / days in
    month; each day takes its week's Monday price. Written apart from compute()."""
    one_year_on = start + dt.timedelta(days=364)

    def yrs(d):
        return 2 if d >= one_year_on else 1

    def mstart(d):
        return d.replace(day=1)

    def mshift(m, k):
        t = m.year * 12 + m.month - 1 + k
        return dt.date(t // 12, t % 12 + 1, 1)

    def ndays(m):
        return (mshift(m, 1) - m).days

    def pre_crisis_month(m):  # the same month of the last pre-crisis year
        while m >= dt.date(start.year, start.month, 1):
            m = mshift(m, -12)
        return m

    war = [m for m in hmrc if m >= dt.date(start.year, start.month, 1)]
    ratio = {f: sum(hmrc[m][f] for m in war) / sum(hmrc[pre_crisis_month(m)][f] for m in war)
             for f in ("diesel", "petrol")}

    def month_vol(m, f):
        return hmrc[m][f] if m in hmrc else hmrc[pre_crisis_month(m)][f] * ratio[f]

    last_hmrc = max(hmrc)
    measured_to = mshift(last_hmrc, 1) - dt.timedelta(days=1)
    cl = max(cpi)

    def cpi_r(day):
        lag = 12 * yrs(day)
        m = mstart(day)
        if m not in cpi:
            m = cl
        return cpi[m] / cpi[mshift(m, -lag)]

    def nett(p):
        return p[0] / (1 + p[2] / 100) - p[1]

    out = {f: {"total": 0.0, "estimated": 0.0} for f in ("diesel", "petrol")}
    pump_extra = {"diesel": 0.0, "petrol": 0.0}
    exvat_extra = 0.0
    nweeks = 0
    w = start
    while w <= end:
        nweeks += 1
        b = w - dt.timedelta(days=364 * yrs(w))
        r = cpi_r(w)
        est = (w + dt.timedelta(days=6)) > measured_to
        for f in ("diesel", "petrol"):
            s = 0.0
            for i in range(7):
                d26, d25 = w + dt.timedelta(days=i), b + dt.timedelta(days=i)
                l26 = month_vol(mstart(d26), f) * share[f] / ndays(mstart(d26))
                l25 = month_vol(mstart(d25), f) * share[f] / ndays(mstart(d25))
                s += (l26 * nett(prices[w][f]) - l25 * nett(prices[b][f]) * r) / 100
            out[f]["total"] += s
            if est:
                out[f]["estimated"] += s
            pump_extra[f] += prices[w][f][0] - prices[b][f][0] * r
        exvat_extra += prices[w]["diesel"][0] / 1.2 - prices[b]["diesel"][0] / 1.2 * r \
            if prices[w]["diesel"][2] == 20 == prices[b]["diesel"][2] else \
            prices[w]["diesel"][0] / (1 + prices[w]["diesel"][2] / 100) - prices[b]["diesel"][0] / (1 + prices[b]["diesel"][2] / 100) * r
        w += dt.timedelta(days=7)
    sizes = {}
    van_km = 58.8 / 4.88 * 1000 * 1.609344
    for l2, l3, label, _, _, fuel in B.SIZES:
        van = l2 == "Vans"
        l100 = per_km[(l2, l3, fuel)] / per_litre[fuel] * 100
        litres_wk = (van_km if van else 10_000) / 365 * 7 * l100 / 100
        sizes[(label, fuel)] = litres_wk * (exvat_extra if van else pump_extra[fuel]) / 100
    return {"totals": out, "sizes": sizes, "weeks": nweeks, "ratio": ratio}


def load_old_inputs():
    S = B.STATIC
    prices = B.load_prices(S / "weekly_road_fuel_prices_2018-2026.csv")
    cpi, _ = B.parse_cpi((S / "ons_cpi_d7bt.csv").read_text(encoding="utf-8-sig"))
    hmrc = B.parse_hmrc(S / "Oils_Tab_Jun_26.ods")
    return prices, cpi, hmrc


def main():
    dukes = B.load_dukes()
    per_km, per_litre = B.load_ghg()
    share = {"diesel": dukes["share_diesel"], "petrol": dukes["share_petrol"]}

    # ------------------------------------------------------------ A
    print("A  Same answers as UK_Diesel_Premium.xlsx on its own inputs (to w/c 14 Sep 2026)")
    wb = openpyxl.load_workbook(WB, data_only=True, read_only=True)
    ce, pv, pa, vo, pw = (wb[s] for s in ("Calc_Economy", "Calc_PerVehicle", "Params", "Volumes", "Prices_Weekly"))
    if ce["B10"].value is None:
        sys.exit("Workbook has no cached values: open and save it in Excel first.")
    wend = pa["C8"].value.date()
    check("workbook window is 2 Mar - w/c 14 Sep 2026", pa["C7"].value.date() == B.START and wend == dt.date(2026, 9, 14))
    oprices, ocpi, ohmrc = load_old_inputs()
    old = B.compute(oprices, ohmrc, ocpi, dukes, (per_km, per_litre), wend)
    t = old["totals"]
    for label, got, cell in [("diesel total", t["diesel"]["total"], "B10"), ("diesel per day", t["diesel"]["per_day"], "E10"),
                             ("petrol total", t["petrol"]["total"], "H10"), ("all road fuel", t["all"]["total"], "K10"),
                             ("diesel on estimated volumes", t["diesel"]["estimated"], "E15"),
                             ("diesel on measured volumes", t["diesel"]["measured"], "E16")]:
        check(f"{label} = workbook Calc_Economy {cell}", close(got, ce[cell].value, 1e-9), f"{got:,.3f} vs {ce[cell].value:,.3f}")
    check("estimated weeks = workbook E14", old["window"]["est_weeks"] == ce["E14"].value)
    check("gap-fill ratios = workbook Volumes K10/K11",
          close(old["gapfill"]["diesel"] + 1, vo["K10"].value, 1e-12) and close(old["gapfill"]["petrol"] + 1, vo["K11"].value, 1e-12))
    sz = {(s["label"], s["fuel"]): s["gbp"] for s in old["sizes"]}
    check("average van £ = Calc_PerVehicle D18", close(sz[("Average diesel van", "diesel")], pv["D18"].value, 1e-9),
          f"£{sz[('Average diesel van', 'diesel')]:.2f}")
    car_t_e = 10_000 * 7 / 365 * 6.91 / 100 * sum(r["diesel"]["pump_extra"] for r in old["weeks"]) / 100
    check("car at T&E's 6.91 L/100km = Calc_PerVehicle D31", close(car_t_e, pv["D31"].value, 1e-9), f"£{car_t_e:.2f}")
    with open(SIZE_CSV, encoding="utf-8") as f:
        fl = {r["Vehicle"]: float(r["Extra diesel cost since 2 Mar (£)"]) for r in csv.DictReader(f)}
    diesel_sizes = {s["label"]: s["gbp"] for s in old["sizes"] if s["fuel"] == "diesel"}
    check("8 diesel car/van sizes = FL_Diesel_Premium_By_Size.csv (whole £)",
          all(round(diesel_sizes[k]) == v for k, v in fl.items()), str({k: round(v) for k, v in diesel_sizes.items()}))
    # loaders vs the workbook's own source sheets
    wbp = {}
    for r in pw.iter_rows(min_row=3, values_only=True):
        if r[0] is None:
            break
        wbp[r[0].date()] = (r[1], r[2], r[3], r[4], r[5], r[6])
    check(f"price loader = workbook Prices_Weekly ({len(wbp)} weeks)",
          all(close(oprices[d]["petrol"][0], v[0]) and close(oprices[d]["diesel"][0], v[1]) and oprices[d]["diesel"][1] == v[3]
              and oprices[d]["petrol"][2] == v[4] for d, v in wbp.items()))
    wbv = {}
    for r in vo.iter_rows(min_row=3, max_col=3, values_only=True):
        if r[0] is None:
            break
        if r[1] is not None:
            wbv[r[0].date()] = (r[1], r[2])
    check(f"HMRC ODS loader = workbook Volumes ({len(wbv)} months)",
          all(close(ohmrc[m]["diesel"], v[0], 1e-12) and close(ohmrc[m]["petrol"], v[1], 1e-12) for m, v in wbv.items()))

    # ------------------------------------------------------------ B
    print("B  Independent day-level re-derivation")
    ind_old = rederive(oprices, ohmrc, ocpi, share, per_km, per_litre, B.START, wend)
    check("re-derivation = workbook diesel total (B10)", close(ind_old["totals"]["diesel"]["total"], ce["B10"].value, 1e-9))
    check("re-derivation = workbook diesel estimated (E15)", close(ind_old["totals"]["diesel"]["estimated"], ce["E15"].value, 1e-9))
    check("re-derivation = workbook petrol total (H10)", close(ind_old["totals"]["petrol"]["total"], ce["H10"].value, 1e-9))

    res = json.loads(B.F_RESULTS.read_text())
    prices = B.load_prices()
    cpi, _ = B.load_cpi()
    hpath, hmrc = B.load_hmrc()
    check("results were built from the current HMRC file", res["meta"]["hmrc_file"] == hpath.name, hpath.name)
    end = dt.date.fromisoformat(res["window"]["end"])
    check("results end at the latest DESNZ week", end == max(prices), f"w/c {end}")
    ind = rederive(prices, hmrc, cpi, share, per_km, per_litre, B.START, end)
    for f in ("diesel", "petrol"):
        check(f"{f} total = re-derivation", close(res["totals"][f]["total"], ind["totals"][f]["total"], 1e-9),
              f"£{res['totals'][f]['total']:,.2f}m")
        check(f"{f} estimated part = re-derivation", close(res["totals"][f]["estimated"], ind["totals"][f]["estimated"], 1e-9),
              f"£{res['totals'][f]['estimated']:,.2f}m")
    check("gap-fill ratios = re-derivation", close(res["gapfill"]["diesel"] + 1, ind["ratio"]["diesel"], 1e-12)
          and close(res["gapfill"]["petrol"] + 1, ind["ratio"]["petrol"], 1e-12))
    check("weeks in window = re-derivation", res["window"]["weeks"] == ind["weeks"])
    bad = [s["label"] for s in res["sizes"] if not close(s["gbp"], ind["sizes"][(s["label"], s["fuel"])], 1e-9)]
    check(f"all {len(res['sizes'])} per-vehicle figures = re-derivation", not bad, ", ".join(bad))
    yago = end - dt.timedelta(days=364)
    # penny rounding half up, as Excel ROUND (written out here, not B.pounds, so the check stays independent)
    pen = lambda x: float(Decimal(repr(round(x, 9))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    okf = all(abs(r["now"] - pen(r["litres"] * prices[end][r["fuel"]][0] / 100)) < 0.005
              and abs(r["year_ago"] - pen(r["litres"] * prices[yago][r["fuel"]][0] / 100)) < 0.005
              and abs(r["extra_year"] - (r["now"] - r["year_ago"])) < 0.005 for r in res["fills"])
    check("per-fill figures = litres x pump price, latest vs a year ago", okf)
    okb = all(close(res["prices"]["now"][f]["duty"] + res["prices"]["now"][f]["vat"] + res["prices"]["now"][f]["rest"],
                    prices[end][f][0]) and close(res["prices"]["now"][f]["vat"], prices[end][f][0] * (1 - 1 / 1.2))
              for f in ("diesel", "petrol"))
    check("litre breakdown adds up to the pump price (VAT = 1/6 of pump)", okb)

    # ------------------------------------------------------------ C
    print("C  Sources")
    since = [d for d in prices if d >= dt.date(2025, 3, 1)]
    check("VAT 20% on both fuels every week since Mar 2025", all(prices[d][f][2] == 20 for d in since for f in ("diesel", "petrol")))
    duties = sorted({prices[d][f][1] for d in since for f in ("diesel", "petrol")})
    check("duty between 40p and 80p", all(40 <= x <= 80 for x in duties), f"rates seen: {duties}")
    if duties != [52.95]:
        warn(f"fuel duty changed in the window ({duties}); ex-tax prices take each week's own rate, so the method holds")
    ann = sum(v["diesel"] for m, v in hmrc.items() if m.year == 2025)
    check("HMRC 2025 diesel within 25-28bn litres", 25_000 <= ann <= 28_000, f"{ann:,.0f} ML")
    check(f"DUKES {dukes['year']} road share of diesel 80-95%", 0.80 <= share["diesel"] <= 0.95, f"{share['diesel']:.4%}")
    check(f"DUKES {dukes['year']} road share of petrol is 100%", close(share["petrol"], 1.0, 1e-12))
    check("DESNZ weeks continuous to the latest", all((b - a).days == 7 for a, b in zip(sorted(prices), sorted(prices)[1:])))
    age = (dt.date.today() - max(prices)).days
    if age > 15:
        warn(f"latest DESNZ week is {age} days old")
    check("pump prices in a plausible range in the window (100-300p)",
          all(100 <= prices[d][f][0] <= 300 for d in prices if d >= B.START for f in ("diesel", "petrol")))

    # ------------------------------------------------------------ D
    print("D  Published page")
    art = (B.OUT / "artifact" / "UK_Fuel_Price_Tracker.html").read_text(encoding="utf-8")
    full = (B.OUT / "UK_Fuel_Price_Tracker.html").read_text(encoding="utf-8")
    check("artifact copy: <title> in the first 8KB, no html/head/body wrapper",
          "<title>UK fuel price tracker</title>" in art[:8192] and "<body" not in art and "<head>" not in art)
    nl = B.NETLIFY
    check("Netlify copy is noindex (page meta, _headers, page function header)",
          'name="robots" content="noindex' in full and "noindex" in (nl / "public" / "_headers").read_text()
          and "x-robots-tag" in (nl / "functions" / "page.mjs").read_text() and not (nl / "public" / "index.html").exists())
    bundle_data = json.loads((nl / "bundle" / "data.mjs").read_text(encoding="utf-8").split("export default ", 1)[1].rstrip().rstrip(";"))
    check("Netlify bundle carries the same data as the page", bundle_data["prices"]["latest"] == res["prices"]["latest"]
          and abs(bundle_data["totals"]["all"]["total"] - res["totals"]["all"]["total"]) < 0.01)
    m = re.search(r"const D = (\{.*?\});\n", art, re.S)
    check("page carries its data", m is not None and "/*__DATA__*/" not in art)
    if m:
        pg = json.loads(m.group(1))
        check("page totals = results file", all(abs(pg["totals"][k]["total"] - res["totals"][k]["total"]) < 0.01 and
                                                abs(pg["totals"][k]["estimated"] - res["totals"][k]["estimated"]) < 0.01
                                                for k in ("diesel", "petrol", "all")))
        check("page latest prices = DESNZ latest week", pg["prices"]["latest"] == end.isoformat() and
              abs(pg["prices"]["now"]["diesel"]["pump"] - prices[end]["diesel"][0]) < 1e-6)
        check("page weekly bars sum to the totals",
              abs(sum(w["diesel"] for w in pg["weeks"]) - res["totals"]["diesel"]["total"]) < 0.05)
    css = art[art.index("<style>"):art.index("</style>")]
    # chart colour tokens: old design (diesel ... bev-2) and story design since 2026-11-11 (indigo ... beige);
    # --burgundy / --night are page text and background, not chart colours
    chart_tokens = re.findall(r"--(?:diesel|petrol|duty|vat|van|good|bev|bev-2|indigo|berry|orange|green|green-2|beige):\s*(#[0-9a-fA-F]{6})", css)
    check("every chart colour is a T&E palette colour", chart_tokens and all(c.lower() in PALETTE for c in chart_tokens),
          ", ".join(sorted(set(chart_tokens))))
    text = re.sub(r"<[^>]+>", " ", art)
    check("house wording: no 'lorry', no bare 'EV'", not re.search(r"\blorr(y|ies)\b", text, re.I)
          and not re.search(r"\bEVs?\b", text))
    # the Land's End to John o' Groats map (lejog_route.py: hand-kept waypoints, sourced road length), since 2026-11-11
    import lejog_route
    f_rt, cum_rt = lejog_route.miles()
    check("map route: Land's End (0) to John o' Groats (837 road miles), distance rises at every waypoint",
          cum_rt[0] == 0 and cum_rt[-1] == lejog_route.ROAD_MILES == 837 and all(b > a for a, b in zip(cum_rt, cum_rt[1:]))
          and lejog_route.WAYPOINTS[0][0] == "Land's End" and lejog_route.WAYPOINTS[-1][0] == "John o' Groats",
          f"{len(cum_rt)} waypoints")
    check("map route: road miles are 5-25% longer than the straight lines between waypoints", 1.05 <= f_rt <= 1.25, f"x{f_rt:.3f}")
    m_rt = re.search(r'"route":(\{"total".*?\]\]\})', art, re.S)
    rt = json.loads(m_rt.group(1)) if m_rt else {}
    check("page carries the route: same waypoints and miles as lejog_route.py, inside the map",
          bool(rt) and rt["total"] == 837 and len(rt["pts"]) == len(lejog_route.WAYPOINTS)
          and all(abs(p[2] - c) < 0.06 and p[3] == w[0] for p, c, w in zip(rt["pts"], cum_rt, lejog_route.WAYPOINTS))
          and all(0 <= p[0] <= 520 and p[1] >= rt["top"] for p in rt["pts"]) and 'id="chMap"' in art)
    # "What does £X of fuel buy?": the commuting basis (DfT NTS0409, re-read here from the table itself)
    m_cm = re.search(r'"commute":(\{.*?\})', art)
    cm = json.loads(m_cm.group(1)) if m_cm else {}
    nts = None
    try:
        import zipfile
        import xml.etree.ElementTree as ET
        T_ = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
        P_ = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}p"
        root_ = ET.fromstring(zipfile.ZipFile(B.ROOT / "data" / "commute" / "nts0409.ods").read("content.xml"))
        got = {}
        for tbl in root_.iter(T_ + "table"):
            for r in tbl.iter(T_ + "table-row"):
                cells = [" ".join("".join(p.itertext()) for p in c.findall(P_)) for c in r.findall(T_ + "table-cell")]
                if len(cells) > 2 and cells[0] == "2025" and cells[1] == "Car or van driver":
                    got[tbl.get(T_ + "name")] = float(cells[2].replace(",", ""))
        nts = (got.get("NTS0409b_distance"), got.get("NTS0409a_trips"))
    except Exception as e:  # noqa: BLE001
        nts = (None, str(e))
    check("commuting basis: page = DfT NTS0409 2025 car-driver commuting (miles / trips), 2 trips x 20 days a month",
          bool(cm) and nts == (cm["nts_miles"], cm["nts_trips"]) and abs(cm["trip_miles"] - cm["nts_miles"] / cm["nts_trips"]) < 1e-9
          and cm["days_per_month"] == 20 and 'id="chains"' in art, f"{cm.get('trip_miles', 0):.2f} miles a trip; NTS {nts}")

    # ------------------------------------------------------------ E
    print("E  Stress tests")
    data = (prices, hmrc, cpi, dukes, (per_km, per_litre))
    check("measured + estimated = total (each fuel)", all(close(res["totals"][f]["measured"] + res["totals"][f]["estimated"],
                                                                res["totals"][f]["total"]) for f in ("diesel", "petrol", "all")))
    check("vehicle-type split sums to the diesel total", close(sum(s["total"] for s in res["split"]), res["totals"]["diesel"]["total"]))
    first = B.compute(*data, end=B.START)
    check("one-week window = that week's own premium", close(first["totals"]["diesel"]["total"], res["weeks"][0]["diesel"]["premium"]))
    mid = B.compute(*data, end=dt.date(2026, 6, 22))
    check("window to w/c 22 Jun is fully measured", mid["totals"]["diesel"]["estimated"] == 0 and mid["window"]["est_weeks"] == 0)
    ind_mid = rederive(prices, hmrc, cpi, share, per_km, per_litre, B.START, dt.date(2026, 6, 22))
    check("w/c 22 Jun window = re-derivation", close(mid["totals"]["diesel"]["total"], ind_mid["totals"]["diesel"]["total"], 1e-9))
    # a +10p diesel price shock in the latest week raises the diesel premium by its volume x 10p/1.2
    p2 = copy.deepcopy(prices)
    pump, duty, vat = p2[end]["diesel"]
    p2[end]["diesel"] = (pump + 12, duty, vat)
    bumped = B.compute(p2, hmrc, cpi, dukes, (per_km, per_litre))
    expect = res["weeks"][-1]["diesel"]["ml"] * 10 / 100
    check("+12p pump (= +10p ex-VAT) in one week moves diesel by litres x 10p",
          close(bumped["totals"]["diesel"]["total"] - res["totals"]["diesel"]["total"], expect, 1e-9), f"£{expect:.2f}m")
    # a duty rise passed straight through to the pump leaves the ex-tax premium unchanged
    p3 = copy.deepcopy(prices)
    for f in ("diesel", "petrol"):
        pump, duty, vat = p3[end][f]
        p3[end][f] = (pump + 5 * 1.2, duty + 5, vat)
    duty_case = B.compute(p3, hmrc, cpi, dukes, (per_km, per_litre))
    check("a 5p duty rise passed through leaves the cost figure unchanged",
          close(duty_case["totals"]["all"]["total"], res["totals"]["all"]["total"], 1e-9))
    # a synthetic new HMRC month equal to the estimate leaves totals unchanged but moves it to measured
    h2 = copy.deepcopy(hmrc)
    nxt = B.month_add(max(hmrc), 1)
    h2[nxt] = {f: hmrc[B.month_add(nxt, -12)][f] * (1 + res["gapfill"][f]) for f in ("diesel", "petrol")}
    newm = B.compute(prices, h2, cpi, dukes, (per_km, per_litre))
    check("new HMRC month shrinks the estimated weeks", newm["window"]["est_weeks"] < res["window"]["est_weeks"],
          f"{res['window']['est_weeks']} -> {newm['window']['est_weeks']}")
    ind_new = rederive(prices, h2, cpi, share, per_km, per_litre, B.START, end)
    check("new HMRC month: compute = re-derivation", close(newm["totals"]["diesel"]["total"], ind_new["totals"]["diesel"]["total"], 1e-9))
    # after 1 Mar 2027 the baseline stays in the pre-crisis year (two years back)
    p4 = copy.deepcopy(prices)
    d = max(p4)
    while d < dt.date(2027, 3, 15):
        d += dt.timedelta(days=7)
        p4[d] = copy.deepcopy(p4[d - dt.timedelta(days=7)])
    late = B.compute(p4, hmrc, cpi, dukes, (per_km, per_litre))
    lw = late["weeks"][-1]
    wk = {r["week"]: r["base"] for r in late["weeks"]}
    check("w/c 22 Feb 2027 vs 2026 (364 days); w/c 1 Mar 2027 on vs 2025 (728 days)",
          wk["2027-02-22"] == "2026-02-23" and wk["2027-03-01"] == "2025-03-03" and wk["2027-03-15"] == "2025-03-17",
          f"{wk['2027-02-22']}, {wk['2027-03-01']}, {wk['2027-03-15']}")
    ind_late = rederive(p4, hmrc, cpi, share, per_km, per_litre, B.START, dt.date(2027, 3, 15))
    check("post-2027 window: compute = re-derivation",
          close(late["totals"]["diesel"]["total"], ind_late["totals"]["diesel"]["total"], 1e-9))

    # ------------------------------------------------------------ F
    print("F  Netlify function's JavaScript copy (netlify/lib/core.mjs) = the Python")
    node = shutil.which("node")
    if not node:
        check("node available to run the JavaScript copy", False)
    else:
        def run_js(prices_path, cpi_path, end_=None):
            r = subprocess.run([node, "tools/local_compute.mjs", str(prices_path), str(cpi_path)] + ([end_] if end_ else []),
                               capture_output=True, text=True, encoding="utf-8", cwd=B.NETLIFY)
            if r.returncode:
                raise RuntimeError(r.stderr.strip()[:500])
            return json.loads(r.stdout)

        def diff(a, b, path="", tol=1e-9):
            if isinstance(b, dict):
                out = [f"{path}: missing {k}" for k in b if k not in a]
                for k in b:
                    if k in a:
                        out += diff(a[k], b[k], f"{path}.{k}", 0.006 if k in ("extra_year", "extra_pre") else tol)
                return out
            if isinstance(b, list):
                if len(a) != len(b):
                    return [f"{path}: length {len(a)} vs {len(b)}"]
                return [d for i, (x, y) in enumerate(zip(a, b)) for d in diff(x, y, f"{path}[{i}]", tol)]
            if isinstance(b, bool) or not isinstance(b, (int, float)):
                return [] if a == b else [f"{path}: {a!r} vs {b!r}"]
            return [] if abs(a - b) <= tol * max(1.0, abs(b)) else [f"{path}: {a} vs {b}"]

        try:
            js = run_js(B.F_PRICES, B.F_CPI)
            want = {k: v for k, v in res.items() if k != "meta"}
            d = diff(js["res"], json.loads(json.dumps(want)))
            check("JS result = Python result, every field (current data)", not d, "; ".join(d[:4]))
            check("JS sanity checks pass on current data", not js["sanity"], "; ".join(js["sanity"]))
            check("JS page render fills the template", js["html_ok"])
            jso = run_js(B.STATIC / "weekly_road_fuel_prices_2018-2026.csv", B.STATIC / "ons_cpi_d7bt.csv", "2026-09-14")
            if res["meta"]["hmrc_file"] == "Oils_Tab_Jun_26.ods":
                check("JS on the workbook's inputs = workbook (B10 diesel, E15 estimated, H10 petrol)",
                      close(jso["res"]["totals"]["diesel"]["total"], ce["B10"].value, 1e-9)
                      and close(jso["res"]["totals"]["diesel"]["estimated"], ce["E15"].value, 1e-9)
                      and close(jso["res"]["totals"]["petrol"]["total"], ce["H10"].value, 1e-9),
                      f"£{jso['res']['totals']['diesel']['total']:,.3f}m")
        except Exception as e:  # noqa: BLE001
            check("JavaScript copy runs", False, str(e))

    # ------------------------------------------------------------ G
    print("G  Per person, electricity and cost per mile")
    rn, pp = res.get("running"), res.get("per_person")
    check("results carry running costs and per person", rn is not None and pp is not None)
    if rn and pp:
        check("per person = all-fuel total / ONS mid-2025 population (69,487,000)",
              close(pp["total"], res["totals"]["all"]["total"] * 1e6 / 69_487_000, 1e-12)
              and close(pp["measured"] + pp["estimated"], pp["total"], 1e-9), f"£{pp['total']:.2f}")
        bev = None  # read independently from the GHG workbook
        for row in openpyxl.load_workbook(B.F_GHG, read_only=True, data_only=True)["Factors by Category"].iter_rows(values_only=True):
            if row[1] == "Scope 2" and row[3] == "Cars (by size)" and row[4] == "Average car" \
                    and row[6] == "Battery Electric Vehicle" and row[7] == "km":
                bev = row[9]
        check("BEV kWh/km = DESNZ GHG 2026 average car (Scope 2 SECR)", bev is not None and close(rn["kwh_km"], bev, 1e-12), str(bev))
        caps = sorted(B.OFGEM_CAPS)
        check("Ofgem caps are back-to-back quarters from Jan 2025",
              caps[0][0] == "2025-01-01" and all(B.month_add(dt.date.fromisoformat(a[0]), 3) == dt.date.fromisoformat(b[0])
                                                 for a, b in zip(caps, caps[1:])))
        check("Ofgem rates plausible (15-40p); VAT 5% except 0% Oct 2026 - Mar 2027",
              all(15 <= c[1] <= 40 and c[2] == (0 if "2026-10-01" <= c[0] < "2027-04-01" else 5) for c in caps))
        byq = {c[0]: c[1] for c in caps}

        def cap_q(day):  # the cap of the calendar quarter the day falls in
            q = dt.date(day.year, (day.month - 1) // 3 * 3 + 1, 1).isoformat()
            return byq.get(q, caps[-1][1])

        S = rn["series"]
        ok = len(S["dates"]) == len([d for d in prices if dt.date(2025, 1, 6) <= d <= end])
        bad = []
        for i, ds in enumerate(S["dates"]):
            d = dt.date.fromisoformat(ds)
            for f in ("petrol", "diesel"):
                mpg = 4.54609 / 1.609344 * 100 / rn["l100"][f]
                if not close(S[f][i], prices[d][f][0] * 4.54609 / mpg, 1e-9):
                    bad.append(f"{ds} {f}")
            if S["elec"][i] != cap_q(d) or not close(S["bev_home"][i], bev * 1.609344 * cap_q(d), 1e-12):
                bad.append(f"{ds} bev")
        check(f"weekly pence per mile ({len(S['dates'])} weeks) = mpg route and quarter lookup", ok and not bad, ", ".join(bad[:4]))
        sz = {(x["label"], x["fuel"]): x["l100"] for x in res["sizes"]}
        check("cost-per-mile fuel use = the average-car rows in the per-vehicle chart",
              close(rn["l100"]["petrol"], sz[("Average petrol car", "petrol")]) and close(rn["l100"]["diesel"], sz[("Average diesel car", "diesel")]))
        now_ok = close(rn["now"]["petrol"], S["petrol"][-1]) and close(rn["now"]["bev_home"], S["bev_home"][-1]) \
            and rn["elec_now"]["rate"] == cap_q(end) and rn["elec_year_ago"]["rate"] == cap_q(end - dt.timedelta(days=364))
        check("'now' = latest week; year-ago electricity = cap in force 364 days earlier", now_ok,
              f"{rn['elec_year_ago']['rate']}p -> {rn['elec_now']['rate']}p")
        check("public charging per mile = Zapmap p/kWh x kWh per mile",
              close(rn["now"]["bev_rapid"], B.PUBLIC_CHARGING["rapid"] * bev * 1.609344, 1e-12)
              and close(rn["now"]["bev_slow_fast"], B.PUBLIC_CHARGING["slow_fast"] * bev * 1.609344, 1e-12))
        check("ex-VAT electricity = as paid / (1 + VAT)", all(close(c["ex_vat"] * (1 + c["vat"] / 100), c["rate"]) for c in rn["caps"]))
        check("cap not stale for the latest week", rn["cap_stale"] is False)
        p5 = copy.deepcopy(prices)
        d = max(p5)
        while d < dt.date(2027, 1, 11):
            d += dt.timedelta(days=7)
            p5[d] = copy.deepcopy(p5[d - dt.timedelta(days=7)])
        late = B.compute(p5, hmrc, cpi, dukes, (per_km, per_litre), None, B.make_elec(bev))
        check("a quarter with no cap entered: flagged stale, last rate kept",
              late["running"]["cap_stale"] is True and late["running"]["elec_now"]["rate"] == caps[-1][1])
        m2 = re.search(r"const D = (\{.*?\});\n", art, re.S)
        pg2 = json.loads(m2.group(1)) if m2 else {}
        # section ids of the story design (since 2026-11-11): s3 = how far £X takes you (per mile), car = your car
        check("page carries per person and running costs; per-mile race section present",
              abs(pg2.get("per_person", {}).get("total", -1) - pp["total"]) < 0.01 and 'id="s3"' in art)
        # types of car (DESNZ market segments), re-derived from the GHG file read here
        seg_f, seg_bev, litre = {}, {}, {}
        for row in openpyxl.load_workbook(B.F_GHG, read_only=True, data_only=True)["Factors by Category"].iter_rows(values_only=True):
            if row[3] == "Cars (by market segment)" and row[7] == "km":
                if row[1] == "Scope 1" and row[2] == "Passenger vehicles" and row[6] in ("Diesel", "Petrol") and row[8] == "kg CO2e":
                    seg_f[(row[4], row[6].lower())] = row[9]
                if row[1] == "Scope 2" and row[6] == "Battery Electric Vehicle":
                    seg_bev[row[4]] = row[9]
            if row[2] == "Fuels" and row[7] == "litres" and row[8] == "kg CO2e" and row[1] == "Scope 1" \
                    and row[4] in ("Diesel (average biofuel blend)", "Petrol (average biofuel blend)"):
                litre[row[4].split()[0].lower()] = row[9]
        segs = res.get("segments", [])
        pump_sum = {f: sum(w[f]["pump_extra"] for w in res["weeks"]) for f in ("diesel", "petrol")}
        bad = []
        for sg in segs:
            for f in ("petrol", "diesel"):
                x = sg[f]
                l100 = seg_f[(sg["key"], f)] / litre[f] * 100
                mpg = 4.54609 / 1.609344 * 100 / l100
                ok = close(x["l100"], l100, 1e-12) \
                    and close(x["gbp"], 10_000 / 365 * 7 * l100 / 100 * pump_sum[f] / 100, 1e-9) \
                    and close(x["ppm_now"], prices[end][f][0] * 4.54609 / mpg, 1e-9) \
                    and close(x["year_now"], 10_000 / 1.609344 * x["ppm_now"] / 100, 1e-9) \
                    and close(x["year_then"], 10_000 / 1.609344 * x["ppm_then"] / 100, 1e-9)
                if not ok:
                    bad.append(f"{sg['label']} {f}")
            bv = sg.get("bev", {})
            if not (bv and close(bv["ppm_now"], seg_bev[sg["key"]] * 1.609344 * cap_q(end), 1e-12)
                    and close(bv["year_now"], 10_000 * seg_bev[sg["key"]] * cap_q(end) / 100, 1e-12)):
                bad.append(f"{sg['label']} BEV")
        check(f"types of car: all {len(segs)} DESNZ segments x petrol/diesel/BEV = re-derivation (extra since March, "
              "a year's fuel, pence per mile)", len(segs) == 9 and not bad, ", ".join(bad[:4]))
        # release 1 (2026-11-11): 'Your car' and 'Explore the data' are parked (scripts/_parked/), so not required here
        check("page carries the types of car; ticker, price story, running total, race and area sections present",
              len(pg2.get("segments", [])) == 9 and all(f'id="{x}"' in art for x in ("s1", "s2", "bill", "s3", "area")))
        pt = (B.NETLIFY / "functions" / "page.mjs").read_text()
        check("Netlify page never serves stored data without running costs", "s && s.running" in pt)

    print(f"\n{n - fails}/{n} checks passed" + (f", {warns} warning(s)" if warns else ""))
    sys.exit(1 if fails else 0)


if __name__ == "__main__":
    main()
