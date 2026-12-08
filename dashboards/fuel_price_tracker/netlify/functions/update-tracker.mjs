// Netlify scheduled function: every Tuesday 09:45 UTC (= 09:45 UK in winter, 10:45 in summer) (DESNZ publishes ~09:30).
// Fetches the latest DESNZ weekly road fuel prices and ONS CPI, recalculates with
// lib/core.mjs (the JS copy of build_fuel_price_tracker.py's compute()), runs the
// sanity checks, and stores the page data in Netlify Blobs only if they all pass.
// HMRC volumes, DUKES and GHG factors come from bundle/inputs.mjs (written by the
// local Python build); a new HMRC bulletin is flagged, and the laptop update picks it up.
import { getStore } from "@netlify/blobs";
import inputs from "../bundle/inputs.mjs";
import { parsePrices, parseCpi, compute, sanity, pageData } from "../lib/core.mjs";

const UA = { "User-Agent": "Mozilla/5.0 (T&E analysis)" };
const GOVUK = "https://www.gov.uk/api/content/government/statistics/";
const ONS = "https://www.ons.gov.uk/generator?format=csv&uri=/economy/inflationandpriceindices/timeseries/d7bt/mm23";

async function get(url) {
  const r = await fetch(url, { headers: UA });
  if (!r.ok) throw new Error(`${url} answered ${r.status}`);
  return r.text();
}

export async function runUpdate(store) {
  const status = { run_at: new Date().toISOString(), source: "netlify", ok: false, warnings: [] };
  try {
    const meta = JSON.parse(await get(GOVUK + "weekly-road-fuel-prices"));
    const att = (meta.details?.attachments || []).find(a => a.url.toLowerCase().endsWith(".csv") && ((a.title || "") + a.url).includes("2018"));
    if (!att) throw new Error("no DESNZ 2018-on CSV attachment on gov.uk");
    const prices = parsePrices(await get(att.url));

    let cpi = inputs.cpi, release = inputs.cpi_release;
    try { ({ cpi, release } = parseCpi(await get(ONS))); }
    catch (e) { status.warnings.push(`ONS CPI not fetched (${e.message}); used the copy from the last laptop build`); }

    try {
      const hm = JSON.parse(await get(GOVUK + "hydrocarbon-oils-bulletin"));
      const ods = (hm.details?.attachments || []).find(a => a.url.toLowerCase().endsWith(".ods") && a.url.toLowerCase().includes("oils_tab"));
      if (ods && !ods.url.endsWith("/" + inputs.hmrc_file))
        status.warnings.push(`New HMRC bulletin on gov.uk (${ods.url.split("/").pop()}); volumes here stay on ${inputs.hmrc_file} until the laptop update runs`);
    } catch (e) { status.warnings.push(`HMRC check failed: ${e.message}`); }

    const res = compute(prices, cpi, inputs);
    const errs = sanity(res, prices);
    if (errs.length) throw new Error("sanity checks failed: " + errs.join("; "));
    if (res.running && res.running.cap_stale)
      status.warnings.push(`Ofgem cap from ${res.running.cap_next} not entered (OFGEM_CAPS in build_fuel_price_tracker.py); BEV cost per mile uses the last rate`);
    const prev = await store.get("data", { type: "json" });
    if (prev && prev.prices.latest > res.prices.latest) throw new Error(`fetched prices end ${res.prices.latest}, before the stored ${prev.prices.latest}`);

    const page = pageData(res, { built: status.run_at.slice(0, 19), hmrc_file: inputs.hmrc_file, cpi_release: release,
      dukes_year: inputs.dukes.year, source: "netlify" });
    await store.setJSON("data", page);
    Object.assign(status, { ok: true, latest_week: res.prices.latest, diesel_p: res.prices.now.diesel.pump,
      petrol_p: res.prices.now.petrol.pump, all_total_m: Math.round(res.totals.all.total * 10) / 10,
      estimated_m: Math.round(res.totals.all.estimated * 10) / 10 });
  } catch (e) {
    status.error = String(e.message || e);
  }
  await store.setJSON("status", status);
  const log = (await store.get("log", { type: "json" })) || [];
  log.push(status);
  await store.setJSON("log", log.slice(-60));
  console.log(JSON.stringify(status));
  return status;
}

export default async () => {
  await runUpdate(getStore("fuel-tracker"));
};

export const config = { schedule: "45 9 * * 2" };
