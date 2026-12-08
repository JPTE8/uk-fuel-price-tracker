"""Independent check of London_Van_Fuel_Shocks.xlsx.

1. Source checks on the raw files (borough sums, duty/VAT, data coverage).
2. Re-derives every headline building block in plain Python from the raw files
   (no spreadsheet formulas), opens the workbook in a NEW hidden Excel instance,
   recalculates, and compares.
3. Stress tests: changes Params (windows, tariff band, public charging, calorific
   basis, DUKES scaling, eVan uplift, pre-shock weeks), recalculates in Excel and
   re-derives in Python for each, then restores the defaults.
4. Scans the calculation sheets for Excel errors, then saves (caches values).

    python scripts/check_london_vans.py
"""
import datetime as dt
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_london_vans as B  # loaders and constants only; build() is not run

sys.stdout.reconfigure(encoding="utf-8")
fails = []
n_checks = 0


def check(label, ok, detail=""):
    global n_checks
    n_checks += 1
    if not ok:
        fails.append(f"{label}  {detail}")
        print(f"  [FAIL] {label}  {detail}")


def close(a, b, tol=1e-6):
    return a is not None and b is not None and abs(a - b) <= tol * max(1.0, abs(b))


# ------------------------------------------------------------------ raw data, read once
boroughs, uk, desnz_tot = B.load_subnational()
dukes = B.load_dukes()
traffic = B.load_traffic()
fleet = B.load_fleet()
prices = B.load_prices()
cpi = B.load_cpi()
qep = B.load_qep()
vans = B.load_vansurvey()

PRICE = {r["Date"]: r["ULSD_pump"] / (1 + r["ULSD_vat"] / 100) for _, r in prices.iterrows()}
QEP = {(y * 10 + q): dict(zip(B.BANDS, vals)) for y, q, *vals in qep}
CPI_LATEST_M = max(cpi)
CPI_LATEST = cpi[CPI_LATEST_M]


def m_add(m, k):
    y, mo = divmod(m.month - 1 + k, 12)
    return dt.date(m.year + y, mo + 1, 1)


CPI_RATIO_LATEST = CPI_LATEST / cpi[m_add(CPI_LATEST_M, -12)]
cpi_eff = lambda m: cpi.get(m, CPI_LATEST)
cpi_ratio = lambda m: cpi[m] / cpi[m_add(m, -12)] if (m in cpi and m_add(m, -12) in cpi) else CPI_RATIO_LATEST


def qkey(d):
    return d.year * 10 + (d.month - 1) // 3 + 1


def qprev(k, n=1):
    y, q = divmod(k, 10)
    idx = y * 4 + (q - 1) - n
    return (idx // 4) * 10 + idx % 4 + 1


# ------------------------------------------------------------------ source checks
print("Source checks")
for y in B.SUBNAT_YEARS:
    s = sum(b[y] for b in boroughs.values())
    check(f"{y}: borough sum = DESNZ Inner+Outer London totals", close(s, desnz_tot[y], 1e-9), f"{s} vs {desnz_tot[y]}")
check("33 London boroughs", len(boroughs) == 33)
check("VAT 20% every week from 2020", all(prices["ULSD_vat"] == 20))
d26 = prices[prices["Date"] >= dt.date(2025, 1, 6)]
check("duty 52.95p every week since Jan 2025", (d26["ULSD_duty"] == 52.95).all())
check("QEP has every quarter 2019 Q1 -> latest", len(QEP) == (max(QEP) // 10 - 2019) * 4 + max(QEP) % 10)
check("CPI continuous from Jan 2019", len(cpi) == (CPI_LATEST_M.year - 2019) * 12 + CPI_LATEST_M.month)
check("traffic has 2019-2025 London LGV", all(y in traffic for y in range(2019, 2026)))
check("Van Survey London business share ~75%", 0.70 < vans["lon_bus"] / (vans["lon_bus"] + vans["lon_priv"]) < 0.80)
check("DUKES white diesel has 2019-2025", all(y in dukes[k] for k in ("gcv", "ncv", "lpt") for y in range(2019, 2026)))
for w in [d for d in PRICE if d >= B.CALC_START]:
    if w - dt.timedelta(364) not in PRICE:
        check(f"baseline price week exists for {w}", False)


# ------------------------------------------------------------------ independent derivation
def derive(p):
    # volumes by year
    fy = {}
    for _, y, q, pe, di, be, to in fleet:
        fy.setdefault(y, []).append((pe, be, to))
    bev = {y: sum(v[1] for v in fy[y]) / sum(v[2] for v in fy[y]) for y in fy}
    pet = {y: sum(v[0] for v in fy[y]) / sum(v[2] for v in fy[y]) for y in fy}
    vol = {}
    for y in B.YEARS:
        miles = traffic[y]["lon_lgv"] / 1e9 if y in traffic else traffic[2025]["lon_lgv"] / 1e9 * (1 + p["traffic_growth_2026"])
        ev = p["ev_vkm_2024"] * bev[y] / bev[2024]
        dkm = miles * 1.609344 * (1 - ev - pet[y])
        vol[y] = {"dkm": dkm}
    for y in B.YEARS:
        if y <= 2024:
            ktoe = sum(b[y] for b in boroughs.values())
        else:
            ktoe = sum(b[2024] for b in boroughs.values()) * vol[y]["dkm"] / vol[2024]["dkm"]
        yy = min(y, 2025)
        cv = dukes["ncv"][yy] if p["basis"] == "Net" else dukes["gcv"][yy]
        lit = ktoe * 1000 * p["toe_gj"] / cv * dukes["lpt"][yy] / 1e6 / (1 + p["dukes_excess"])
        days = (dt.date(y + 1, 1, 1) - dt.date(y, 1, 1)).days
        vol[y].update(lit=lit, days=days, kwh=vol[y]["dkm"] * 1000 * p["evan_kwh_km"] * (1 + p["evan_uplift"]),
                      gcv=dukes["gcv"][yy], ncv=dukes["ncv"][yy])

    band = p["band"]
    latest = max(QEP)
    mid = lambda k: dt.date(k // 10, (k % 10) * 3 - 1, 1)
    latest_d = {b_: QEP[latest][b_] - QEP[latest - 10][b_] * cpi_ratio(mid(latest)) for b_ in B.BANDS}

    pre = {}
    for k in (1,):
        st = p["start"]
        wk = [PRICE[d] for d in PRICE if st - dt.timedelta(7 * p["pre_weeks"]) <= d < st]
        mb = (st - dt.timedelta(1)).replace(day=1)
        pq = qprev(qkey(st))
        pre[k] = {"price": sum(wk) / len(wk), "cpi": cpi_eff(mb), "elec": QEP[pq][band], "elec_cpi": cpi_eff(mid(pq))}

    s = p["public_share"]
    out = {k: dict.fromkeys(["weeks", "lit", "km", "kwh", "prem_d", "prem_dp", "prem_e", "prem_ep", "net", "netp", "net_nom",
                              "bill_d", "bill_e", "gap", "e_dep", "e_pub", "e_vs", "e_sm", "e_dep_p", "e_pub_lvl",
                              "prem_e_est", "dd_sum", "de_sum", "prem_d_nom"], 0.0) for k in (1,)}
    for w in sorted(d for d in PRICE if d >= B.CALC_START):
        k = 1 if p["start"] <= w <= p["end"] else 0
        if not k:
            continue
        m = w.replace(day=1)
        c, rat = cpi_eff(m), cpi_ratio(m)
        defl = CPI_LATEST / c
        dd = PRICE[w] - PRICE[w - dt.timedelta(364)] * rat
        ddp = PRICE[w] - pre[k]["price"] * c / pre[k]["cpi"]
        v = vol[w.year]
        lit, km, kwh = v["lit"] / v["days"] * 7, v["dkm"] * 1000 / v["days"] * 7, v["kwh"] / v["days"] * 7
        q = qkey(w)
        est = q not in QEP

        def delta(b_):
            return latest_d[b_] if est else QEP[q][b_] - QEP[q - 10][b_] * rat

        epe = QEP[q - 10][band] * rat + latest_d[band] if est else QEP[q][band]
        de = delta(band)
        dep = epe - pre[k]["elec"] * c / pre[k]["elec_cpi"]
        dpub = p["pub_rise"]
        lvl = p["pub_level"]
        o = out[k]
        prem_d = lit * dd / 100 * defl
        prem_e = kwh * ((1 - s) * de + s * dpub) / 100 * defl
        vals = {"weeks": 1, "lit": lit, "km": km, "kwh": kwh, "prem_d": prem_d, "prem_dp": lit * ddp / 100 * defl,
                "prem_e": prem_e, "prem_ep": kwh * ((1 - s) * dep + s * dpub) / 100 * defl,
                "bill_d": lit * PRICE[w] / 100 * defl, "bill_e": kwh * ((1 - s) * epe + s * lvl) / 100 * defl,
                "e_dep": kwh * de / 100 * defl, "e_pub": kwh * dpub / 100 * defl,
                "e_vs": kwh * delta("Very Small") / 100 * defl, "e_sm": kwh * delta("Small/Medium") / 100 * defl,
                "e_dep_p": kwh * dep / 100 * defl, "e_pub_lvl": kwh * lvl / 100 * defl,
                "prem_e_est": prem_e if est else 0.0, "dd_sum": dd, "de_sum": de, "prem_d_nom": prem_d / defl}
        vals["net"] = vals["prem_d"] - vals["prem_e"]
        vals["netp"] = vals["prem_dp"] - vals["prem_ep"]
        vals["net_nom"] = vals["net"] / defl
        vals["gap"] = vals["bill_d"] - vals["bill_e"]
        for key, val in vals.items():
            o[key] += val
    for k in (1,):
        out[k]["dd_avg"] = out[k]["dd_sum"] / out[k]["weeks"]
        out[k]["de_avg"] = out[k]["de_sum"] / out[k]["weeks"]
    biz = vans["lon_bus"] / (vans["lon_bus"] + vans["lon_priv"])
    head = {k: {"net_all": out[k]["net"], "net_biz": out[k]["net"] * biz, "netp_biz": out[k]["netp"] * biz,
                "per_van": out[k]["net"] / out[k]["km"] * vans["lon_bus_avg"] * 1.609344 * out[k]["weeks"] * 7 / 365}
            for k in (1,)}
    # sensitivity rows, independent formulas
    sens = []
    for fn in (lambda k: out[k]["net"], lambda k: out[k]["netp"],
               lambda k: out[k]["prem_d"] * (1 + p["dukes_excess"]) - out[k]["prem_e"],
               lambda k: out[k]["prem_d"] * vol[yr(k)]["gcv"] / vol[yr(k)]["ncv"] - out[k]["prem_e"],
               lambda k: out[k]["prem_d"] * vol[yr(k)]["dkm"] * B.DEFAULTS["ghg_l100"] * 10 / vol[yr(k)]["lit"] - out[k]["prem_e"],
               lambda k: out[k]["prem_d"] - out[k]["e_vs"], lambda k: out[k]["prem_d"] - out[k]["e_sm"],
               lambda k: out[k]["prem_d"] - 0.5 * out[k]["e_dep"] - 0.5 * out[k]["e_pub"],
               lambda k: out[k]["prem_d"] - out[k]["e_pub"], lambda k: out[k]["prem_d"] - 1.15 * out[k]["prem_e"],
               lambda k: out[k]["net_nom"], lambda k: min(out[k]["prem_d"], out[k]["prem_dp"]) - 1.15 * out[k]["e_pub"],
               lambda k: out[k]["prem_d"] * (1 + p["dukes_excess"]) * vol[yr(k)]["gcv"] / vol[yr(k)]["ncv"] - out[k]["prem_e"]):
        sens.append(fn(1))
    return out, head, sens, vol


yr = lambda k: 2026


# ------------------------------------------------------------------ Excel
import win32com.client  # noqa: E402

BB_KEYS = ["weeks", "lit", "km", "kwh", "prem_d", "prem_dp", "prem_e", "prem_ep", "net", "netp", "net_nom", "bill_d",
           "bill_e", "gap", "e_dep", "e_pub", "e_vs", "e_sm", "e_dep_p", "e_pub_lvl", "prem_e_est", "dd_avg", "de_avg",
           "prem_d_nom"]
PARAM_CELLS = {"start": "C8", "end": "C9", "pre_weeks": "C10", "toe_gj": "C13", "basis": "C14", "dukes_excess": "C15",
               "traffic_growth_2026": "C16", "ev_vkm_2024": "C17", "evan_kwh_km": "C20", "evan_uplift": "C21", "band": "C22",
               "public_share": "C23", "pub_rise": "C24", "pub_level": "C25"}


def to_date(v):
    return dt.date(v.year, v.month, v.day) if hasattr(v, "year") else v


def read_params(book):
    s = book.Worksheets("Params")
    p = {k: s.Range(c).Value for k, c in PARAM_CELLS.items()}
    for k in ("start", "end"):
        p[k] = to_date(p[k])
    p["pre_weeks"] = int(p["pre_weeks"])
    return p


def compare(book, tag):
    p = read_params(book)
    out, head, sens, vol = derive(p)
    sm = book.Worksheets("Summary")
    for i, key in enumerate(BB_KEYS):
        r = B.BB_ROW0 + i
        check(f"{tag}: {key}", close(sm.Range(f"C{r}").Value, out[1][key]),
              f"sheet {sm.Range(f'C{r}').Value} vs python {out[1][key]}")
    check(f"{tag}: headline net all vans", close(sm.Range("C20").Value, head[1]["net_all"]))
    check(f"{tag}: headline net business", close(sm.Range("C21").Value, head[1]["net_biz"]))
    check(f"{tag}: per business van", close(sm.Range("C22").Value, head[1]["per_van"]))
    check(f"{tag}: per day business", close(sm.Range("C23").Value, head[1]["net_biz"] / (out[1]["weeks"] * 7)))
    check(f"{tag}: pre-shock business", close(sm.Range("C29").Value, head[1]["netp_biz"]))
    biz = vans["lon_bus"] / (vans["lon_bus"] + vans["lon_priv"])
    ss = book.Worksheets("Sensitivity")
    for i, want in enumerate(sens):
        check(f"{tag}: sensitivity row {7 + i}", close(ss.Range(f"C{7 + i}").Value, want),
              f"sheet {ss.Range(f'C{7 + i}').Value} vs python {want}")
        check(f"{tag}: sensitivity row {7 + i} business", close(ss.Range(f"E{7 + i}").Value, want * biz))
    lo, hi = min(sens[:11]) * biz, max(sens[:11]) * biz
    want_txt = f"£{lo:,.0f}m and £{hi:,.0f}m".replace("£-", "-£")
    check(f"{tag}: range text", ss.Range("E20").Value == want_txt, f"{ss.Range('E20').Value} vs {want_txt}")
    vs = book.Worksheets("Volumes")
    for j, y in enumerate(B.YEARS):
        col = chr(67 + j)
        check(f"{tag}: litres {y}", close(vs.Range(f"{col}19").Value, vol[y]["lit"]),
              f"sheet {vs.Range(f"{col}19").Value} vs {vol[y]['lit']}")
    return out, head


def scan_errors(book):
    for name in ("Summary", "Sensitivity", "Params", "Volumes", "Calc_Weekly", "Crosscheck", "Src_Elec"):
        ur = book.Worksheets(name).UsedRange.Value
        bad = [(i, j, v) for i, row in enumerate(ur or []) for j, v in enumerate(row or [])
               if isinstance(v, int) and v < -2146820000]      # COM returns Excel errors as negative ints
        check(f"no Excel errors on {name}", not bad, str(bad[:3]))


xl = win32com.client.DispatchEx("Excel.Application")   # a NEW, hidden instance
xl.Visible, xl.DisplayAlerts = False, False
try:
    book = xl.Workbooks.Open(B.OUT)
    xl.CalculateFull()
    print("Central case")
    check("Volumes litres row is row 19 (checker assumption)",
          str(book.Worksheets("Volumes").Range("B19").Value).startswith("Litres used"))
    out, head = compare(book, "central")
    scan_errors(book)
    x = book.Worksheets("Crosscheck")
    check("crosscheck: borough sums = DESNZ totals", all(abs(x.Range(f"{c}14").Value) < 1e-9 for c in "CDEFGH"))
    check("crosscheck: ECUK 2023 within 5%", abs(x.Range("C23").Value) < 0.05, f"{x.Range('C23').Value:+.1%}")
    l100 = [x.Range(f"{c}7").Value for c in "CDEFGH"]
    check("crosscheck: implied London L/100km between 9 and 13", all(9 < v < 13 for v in l100), str(l100))
    central = {"out": out, "head": head}

    sp = book.Worksheets("Params")
    defaults = {c: sp.Range(c).Formula for c in PARAM_CELLS.values()}
    stress = [
        ("short window", {"C8": "2026-04-06", "C9": "2026-08-31"}),
        ("Very Small band + 50% public", {"C22": "Very Small", "C23": 0.5}),
        ("Net CV, no DUKES scaling, +15% eVan", {"C14": "Net", "C15": 0, "C21": 0.15}),
        ("8 pre-shock weeks, Medium band", {"C10": 8, "C22": "Medium"}),
        ("2026 traffic -3%, EV vkm 4%", {"C16": -0.03, "C17": 0.04}),
        ("window from Jun 2025 (spans 2025 volumes)", {"C8": "2025-06-02"}),
        ("Jan start, 2 pre-shock weeks", {"C8": "2026-01-05", "C10": 2}),
    ]
    for tag, changes in stress:
        print(f"Stress: {tag}")
        for c, val in changes.items():
            sp.Range(c).Value = (dt.datetime.fromisoformat(val) if isinstance(val, str) and val[:2] == "20" else val)
        xl.CalculateFull()
        compare(book, tag)
        for c in changes:
            sp.Range(c).Formula = defaults[c]
        xl.CalculateFull()
    out2, head2 = compare(book, "restored")
    check("defaults restored exactly", all(close(head2[k]["net_biz"], central["head"][k]["net_biz"], 1e-12) for k in (1,)))
    book.Save()
    book.Close()
finally:
    xl.Quit()

h = central["head"][1]
o = central["out"][1]
print(f"\nCentral, {o['weeks']} weeks (2026 prices): extra diesel £{o['prem_d']:.1f}m, electricity £{o['prem_e']:.1f}m")
print(f"  net all vans £{h['net_all']:.1f}m; business-kept £{h['net_biz']:.1f}m; per business van £{h['per_van']:.0f}")
print(f"\n{n_checks} checks, {len(fails)} failed")
sys.exit(1 if fails else 0)
