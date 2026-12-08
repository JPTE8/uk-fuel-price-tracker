// JavaScript copy of compute() in scripts/build_fuel_price_tracker.py, used by the
// Netlify scheduled function. Keep the two in step: scripts/check_fuel_price_tracker.py
// (section F) runs this file on the same inputs as the Python and fails if any
// figure differs. Fixed inputs (HMRC volumes, DUKES road shares, DESNZ GHG factors,
// parameters) arrive in `inputs`, written by the Python build into bundle/inputs.mjs.

export const PRICE_COLS = ["Date", "ULSP (Ultra low sulphur unleaded petrol) Pump price in pence/litre",
  "ULSD (Ultra low sulphur diesel) Pump price in pence/litre",
  "ULSP (Ultra low sulphur unleaded petrol) Duty rate in pence/litre",
  "ULSD (Ultra low sulphur diesel) Duty rate in pence/litre",
  "ULSP (Ultra low sulphur unleaded petrol) VAT percentage rate",
  "ULSD (Ultra low sulphur diesel) VAT percentage rate"];
const FUELS = ["diesel", "petrol"];

// ---------------------------------------------------------------- dates (ISO strings, UTC)
const toD = s => new Date(s + "T00:00:00Z");
const iso = d => d.toISOString().slice(0, 10);
export const addDays = (s, n) => { const d = toD(s); d.setUTCDate(d.getUTCDate() + n); return iso(d); };
export const monthOf = s => s.slice(0, 7) + "-01";
export const monthAdd = (m, k) => { const y = +m.slice(0, 4), mo = +m.slice(5, 7) - 1 + k;
  const yy = y + Math.floor(mo / 12), mm = ((mo % 12) + 12) % 12; return `${yy}-${String(mm + 1).padStart(2, "0")}-01`; };
const daysInMonth = m => (toD(monthAdd(m, 1)) - toD(m)) / 864e5;
const weekday = s => (toD(s).getUTCDay() + 6) % 7; // Monday = 0

// ---------------------------------------------------------------- parsers
export function parsePrices(text) {
  const lines = text.replace(/^﻿/, "").split(/\r?\n/).filter(l => l.trim());
  const head = lines[0].split(",").map(c => c.trim());
  if (JSON.stringify(head) !== JSON.stringify(PRICE_COLS)) throw new Error("DESNZ CSV header changed: " + lines[0]);
  const out = {};
  for (const l of lines.slice(1)) {
    const r = l.split(",");
    if (!r[0].trim()) continue;
    const [d, m, y] = r[0].split("/").map(Number);
    const day = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    const v = r.slice(1, 7).map(Number);
    if (v.some(x => !Number.isFinite(x))) throw new Error("DESNZ CSV non-numeric row " + l);
    out[day] = { petrol: [v[0], v[2], v[4]], diesel: [v[1], v[3], v[5]] };
  }
  const days = Object.keys(out).sort();
  if (days.some(d => weekday(d) !== 0)) throw new Error("DESNZ CSV has a non-Monday date");
  for (let i = 1; i < days.length; i++) if ((toD(days[i]) - toD(days[i - 1])) / 864e5 !== 7) throw new Error("DESNZ CSV has a missing or repeated week");
  for (const d of days) for (const f of FUELS) {
    const [pump, duty, vat] = out[d][f];
    if (!(pump >= 80 && pump <= 350 && duty >= 40 && duty <= 80 && [5, 15, 17.5, 20].includes(vat)))
      throw new Error(`DESNZ CSV implausible ${f} row ${d}`);
  }
  return out;
}

const MON = { JAN: 1, FEB: 2, MAR: 3, APR: 4, MAY: 5, JUN: 6, JUL: 7, AUG: 8, SEP: 9, OCT: 10, NOV: 11, DEC: 12 };
export function parseCpi(text) {
  const out = {}; let release = "?";
  for (const line of text.replace(/^﻿/, "").split(/\r?\n/)) {
    if (line.startsWith('"Release date"')) release = line.split(",")[1].replace(/"/g, "");
    const m = line.match(/^"(\d{4}) ([A-Za-z]{3})","([0-9.]+)"\s*$/);
    if (m && MON[m[2].toUpperCase()]) out[`${m[1]}-${String(MON[m[2].toUpperCase()]).padStart(2, "0")}-01`] = Number(m[3]);
  }
  const ks = Object.keys(out).sort();
  if (ks.length < 24 || ks[ks.length - 1] < "2026-01-01") throw new Error("ONS CPI file has too few months");
  return { cpi: out, release };
}

// ---------------------------------------------------------------- method
export function compute(prices, cpi, inputs, end = null) {
  const P = inputs.params, hmrc = inputs.hmrc, START = P.start;
  const pdays = Object.keys(prices).sort();
  const latest = pdays[pdays.length - 1];
  end = end || latest;
  const weeks = [];
  for (let w = START; w <= end; w = addDays(w, 7)) weeks.push(w);
  if (!weeks.length) throw new Error("no weeks in the window");
  const hmonths = Object.keys(hmrc).sort(), hmrcLast = hmonths[hmonths.length - 1];
  const share = { diesel: inputs.dukes.share_diesel, petrol: inputs.dukes.share_petrol };
  const lagYears = day => (day < addDays(START, 364) ? 1 : 2);
  const baseMonth = m => monthAdd(m, m < monthAdd(monthOf(START), 12) ? -12 : -24);
  const war = hmonths.filter(m => m >= monthOf(START));
  const ratio = {};
  for (const f of FUELS) ratio[f] = war.reduce((a, m) => a + hmrc[m][f], 0) / war.reduce((a, m) => a + hmrc[baseMonth(m)][f], 0);
  const monthly = (m, f) => (m in hmrc ? [hmrc[m][f], false] : [hmrc[baseMonth(m)][f] * ratio[f], true]);
  const weekVol = (d, f) => { let tot = 0, est = false;
    for (let i = 0; i < 7; i++) { const day = addDays(d, i), m = monthOf(day), [v, e] = monthly(m, f);
      tot += v * share[f] / daysInMonth(m); est = est || e; }
    return [tot, est]; };
  const cks = Object.keys(cpi).sort(), cpiLast = cks[cks.length - 1];
  const cpiRatio = d => { const lag = 12 * lagYears(d), m = monthOf(d);
    return m in cpi ? [cpi[m] / cpi[monthAdd(m, -lag)], false] : [cpi[cpiLast] / cpi[monthAdd(cpiLast, -lag)], true]; };
  const exTax = p => p[0] / (1 + p[2] / 100) - p[1];
  const exVat = p => p[0] / (1 + p[2] / 100);

  const rows = [];
  for (const w of weeks) {
    const b = addDays(w, -364 * lagYears(w));
    if (!(b in prices)) throw new Error("no DESNZ price for baseline week " + b);
    if (!(w in prices)) throw new Error("no DESNZ price for week " + w);
    const [r, rEst] = cpiRatio(w);
    const row = { week: w, base: b, cpi: r, cpi_est: rEst };
    let estAny = false;
    for (const f of FUELS) {
      const [v26, e26] = weekVol(w, f), [v25] = weekVol(b, f);
      const p26 = exTax(prices[w][f]), p25 = exTax(prices[b][f]);
      row[f] = { ml: v26, ml_base: v25, ex_tax: p26, ex_tax_base: p25, premium: (v26 * p26 - v25 * p25 * r) / 100,
        pump_extra: prices[w][f][0] - prices[b][f][0] * r, exvat_extra: exVat(prices[w][f]) - exVat(prices[b][f]) * r };
      estAny = estAny || e26;
    }
    row.estimated = estAny;
    rows.push(row);
  }
  const nDays = weeks.length * 7, tot = {};
  for (const f of FUELS) {
    const t = rows.reduce((a, r) => a + r[f].premium, 0), e = rows.filter(r => r.estimated).reduce((a, r) => a + r[f].premium, 0);
    tot[f] = { total: t, per_day: t / nDays, estimated: e, measured: t - e, est_share: t ? e / t : 0 };
  }
  const allT = tot.diesel.total + tot.petrol.total, allE = tot.diesel.estimated + tot.petrol.estimated;
  tot.all = { total: allT, per_day: allT / nDays, estimated: allE, measured: allT - allE, est_share: allT ? allE / allT : 0 };
  const sm = inputs.ecuk_split.reduce((a, s) => a + s[1], 0);
  const split = inputs.ecuk_split.map(([label, x]) => ({ label, share: x / sm, measured: tot.diesel.measured * x / sm,
    estimated: tot.diesel.estimated * x / sm, total: tot.diesel.total * x / sm }));

  const sumPump = {}; for (const f of FUELS) sumPump[f] = rows.reduce((a, r) => a + r[f].pump_extra, 0);
  const sumExvat = rows.reduce((a, r) => a + r.diesel.exvat_extra, 0);
  const sizes = inputs.sizes.map(([l2, l3, label, size, common, fuel]) => {
    const van = l2 === "Vans", l100 = inputs.per_km[`${l2}|${l3}|${fuel}`] / inputs.per_litre[fuel] * 100;
    const km = van ? P.van_km : P.car_km, p = van ? sumExvat : sumPump[fuel];
    const gbp = km * 7 / 365 * l100 / 100 * p / 100;
    return { label, type: van ? "Van" : "Car", fuel, size, common, l100, mpg: 282.481 / l100, km, gbp,
      per_week: gbp / weeks.length, avg_p: p / weeks.length,
      basis: van ? "excl. VAT (reclaimed), incl. duty" : "incl. duty and VAT", average: label.startsWith("Average") };
  });

  const last = weeks[weeks.length - 1], yago = addDays(last, -364), pre = P.pre_crisis_week;
  // Penny rounding half up, same as pounds() in build_fuel_price_tracker.py and Excel ROUND:
  // first to 9 dp (drops float noise: 50 L x 198.19p = 99.0949999... -> 99.095), then half up -> 99.10.
  const r2 = x => {
    const m = /^(-?)(\d+)\.(\d\d)(\d)/.exec(x.toFixed(9));
    let cents = BigInt(m[2] + m[3]);
    if (m[4] >= "5") cents += 1n;
    return (m[1] ? -1 : 1) * Number(cents) / 100;
  };
  const fills = [];
  for (const [label, litres, fuels, example] of inputs.tanks) for (const f of fuels) {
    const nowP = prices[last][f][0], thenP = prices[yago][f][0], preP = prices[pre][f][0];
    const now = r2(litres * nowP / 100), ya = r2(litres * thenP / 100), pc = r2(litres * preP / 100);
    fills.push({ label, fuel: f, litres, example, now, year_ago: ya, pre_crisis: pc, extra_year: now - ya, extra_pre: now - pc });
  }
  const SEG = "Cars (by market segment)", KPM = 1.609344;
  const segments = (inputs.segments || []).map(([key, label, example, icon]) => {
    const s = { key, label, example, icon, km: P.car_km };
    for (const f of FUELS) {
      const l100 = inputs.per_km[`${SEG}|${key}|${f}`] / inputs.per_litre[f] * 100, gbp = P.car_km * 7 / 365 * l100 / 100 * sumPump[f] / 100;
      s[f] = { l100, mpg: 282.481 / l100, gbp, per_week: gbp / weeks.length,
        year_now: P.car_km * l100 / 100 * prices[last][f][0] / 100, year_then: P.car_km * l100 / 100 * prices[yago][f][0] / 100,
        ppm_now: l100 / 100 * KPM * prices[last][f][0], ppm_then: l100 / 100 * KPM * prices[yago][f][0] };
    }
    return s;
  });
  const hist = pdays.filter(d => d >= P.price_history_from && d <= end);
  const breakdown = (f, d) => { const [pump, duty, vat] = prices[d][f], net = pump / (1 + vat / 100);
    return { pump, duty, vat: pump - net, rest: net - duty }; };
  const peak = f => { let best = null;
    for (const d of pdays) if (d >= START && d <= end) { const v = prices[d][f][0]; if (!best || v > best[0] || (v === best[0] && d > best[1])) best = [v, d]; }
    return best; };
  const per = (k, d) => Object.fromEntries(FUELS.map(f => [f, breakdown(f, d)]));
  const out = {
    window: { start: START, end: last, end_day: addDays(last, 6), weeks: weeks.length, days: nDays,
      measured_to: addDays(monthAdd(hmrcLast, 1), -1), est_weeks: rows.filter(r => r.estimated).length },
    totals: tot, split, sizes, segments, fills, weeks: rows,
    gapfill: { diesel: ratio.diesel - 1, petrol: ratio.petrol - 1, from: war[0], to: hmrcLast },
    prices: { latest: last, year_ago: yago, pre_crisis: pre, now: per("now", last), then: per("then", yago), pre: per("pre", pre),
      peak: { diesel: peak("diesel"), petrol: peak("petrol") },
      series: { dates: hist, diesel: hist.map(d => prices[d].diesel[0]), petrol: hist.map(d => prices[d].petrol[0]),
        diesel_duty: hist.map(d => prices[d].diesel[1]), petrol_duty: hist.map(d => prices[d].petrol[1]) } },
    params: { car_km: P.car_km, van_km: P.van_km, road_share_diesel: share.diesel, road_share_petrol: share.petrol,
      dukes_year: inputs.dukes.year, cpi_last: cpiLast, hmrc_last: hmrcLast, per_litre: inputs.per_litre,
      cpi_estimated_weeks: rows.filter(r => r.cpi_est).length },
  };
  if (inputs.elec) Object.assign(out, runningCosts(prices, inputs, tot, nDays, last, segments));
  return out;
}

// Per person, the Ofgem electricity price and pence per mile: copy of running_costs() in the Python.
function runningCosts(prices, inputs, totals, nDays, end, segments) {
  const E = inputs.elec, kpm = E.km_per_mile, kwh = E.bev_kwh_km;
  const caps = [...E.caps].sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
  const capOn = day => { let c = null; for (const x of caps) if (x[0] <= day) c = x; return c; };
  const l100 = {}; for (const f of FUELS) l100[f] = inputs.per_km[`Cars (by size)|Average car|${f}`] / inputs.per_litre[f] * 100;
  const ppm = (f, d) => l100[f] / 100 * kpm * prices[d][f][0];
  const elecRow = c => ({ start: c[0], rate: c[1], vat: c[2], ex_vat: c[1] / (1 + c[2] / 100) });
  const days = Object.keys(prices).sort().filter(d => d >= E.from && d <= end);
  const series = { dates: days, petrol: days.map(d => ppm("petrol", d)), diesel: days.map(d => ppm("diesel", d)),
    elec: days.map(d => capOn(d)[1]), bev_home: days.map(d => kwh * kpm * capOn(d)[1]) };
  const yago = addDays(end, -364), cNow = capOn(end), cThen = capOn(yago);
  const nxt = monthAdd(caps[caps.length - 1][0], 3), pub = E.public, pop = E.population.value, t = totals.all;
  if (E.seg_kwh) for (const s of segments) { const k = E.seg_kwh[s.key];
    s.bev = { kwh_km: k, ppm_now: k * kpm * cNow[1], ppm_then: k * kpm * cThen[1], year_now: s.km * k * cNow[1] / 100, year_then: s.km * k * cThen[1] / 100 }; }
  return {
    running: { l100, kwh_km: kwh, km_per_mile: kpm, series,
      now: { petrol: ppm("petrol", end), diesel: ppm("diesel", end), bev_home: kwh * kpm * cNow[1],
        bev_slow_fast: kwh * kpm * pub.slow_fast, bev_rapid: kwh * kpm * pub.rapid },
      year_ago: { petrol: ppm("petrol", yago), diesel: ppm("diesel", yago), bev_home: kwh * kpm * cThen[1] },
      elec_now: elecRow(cNow), elec_year_ago: elecRow(cThen), caps: caps.map(elecRow),
      cap_stale: end >= nxt, cap_next: nxt, public: pub },
    per_person: { population: pop, label: E.population.label, source: E.population.source,
      total: t.total * 1e6 / pop, measured: t.measured * 1e6 / pop, estimated: t.estimated * 1e6 / pop,
      per_day_p: t.total * 1e6 / pop / nDays * 100 },
  };
}

// ---------------------------------------------------------------- sanity checks before publishing (function side)
export function sanity(res, prices) {
  const errs = [], close = (a, b) => Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(b));
  for (const k of ["diesel", "petrol", "all"]) {
    const t = res.totals[k];
    if (![t.total, t.estimated, t.measured].every(Number.isFinite)) errs.push(`${k} totals not finite`);
    if (!close(t.measured + t.estimated, t.total)) errs.push(`${k} measured + estimated != total`);
  }
  if (!close(res.weeks.reduce((a, r) => a + r.diesel.premium, 0), res.totals.diesel.total)) errs.push("weekly diesel bars != total");
  if (!close(res.split.reduce((a, s) => a + s.total, 0), res.totals.diesel.total)) errs.push("vehicle split != diesel total");
  for (const f of FUELS) { const b = res.prices.now[f]; if (!close(b.duty + b.vat + b.rest, b.pump)) errs.push(`${f} litre breakdown != pump`); }
  if (res.sizes.some(s => !Number.isFinite(s.gbp))) errs.push("per-vehicle figure not finite");
  for (const r of res.fills) if (Math.abs(r.extra_year - (r.now - r.year_ago)) > 0.005) errs.push("per-fill extra mismatch");
  if (res.running) {
    const n = res.running.now;
    if (![n.petrol, n.diesel, n.bev_home, n.bev_rapid].every(x => Number.isFinite(x) && x > 0 && x < 100)) errs.push("cost per mile implausible");
    if (!(res.per_person.total > -1000 && res.per_person.total < 2000)) errs.push("per-person figure implausible");
  }
  const per_day = res.totals.all.per_day;
  if (!(per_day > -100 && per_day < 200)) errs.push(`implausible £${per_day.toFixed(1)}m a day`);
  return errs;
}

// ---------------------------------------------------------------- page data (same shape as write_page() in the Python)
const rnd = (o, nd = 4) => {
  if (typeof o === "number") return Number.isInteger(o) ? o : Math.round(o * 10 ** nd) / 10 ** nd;
  if (Array.isArray(o)) return o.map(v => rnd(v, nd));
  if (o && typeof o === "object") return Object.fromEntries(Object.entries(o).map(([k, v]) => [k, rnd(v, nd)]));
  return o;
};
export function pageData(res, meta) {
  const page = { ...res };
  page.weeks = res.weeks.map(r => ({ week: r.week, estimated: r.estimated, diesel: r.diesel.premium, petrol: r.petrol.premium,
    d_ml: r.diesel.ml, d_ml_base: r.diesel.ml_base, p_ml: r.petrol.ml, p_ml_base: r.petrol.ml_base,
    d_ex: r.diesel.ex_tax, d_ex_base: r.diesel.ex_tax_base, p_ex: r.petrol.ex_tax, p_ex_base: r.petrol.ex_tax_base }));
  page.meta = meta;
  return rnd(page);
}

export function renderPage(template, data) {
  const blob = JSON.stringify(data).replace(/<\//g, "<\\/");
  return template.replace("/*__DATA__*/", () => blob);
}
