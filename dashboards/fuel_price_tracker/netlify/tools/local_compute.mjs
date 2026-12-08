// Runs lib/core.mjs on local files and prints the result as JSON, so
// scripts/check_fuel_price_tracker.py can compare it with the Python build.
//   node tools/local_compute.mjs <prices.csv> <cpi.csv> [end YYYY-MM-DD]
import { readFileSync } from "node:fs";
import inputs from "../bundle/inputs.mjs";
import { parsePrices, parseCpi, compute, sanity, pageData, renderPage } from "../lib/core.mjs";
import template from "../bundle/template.mjs";

const [pricesPath, cpiPath, end] = process.argv.slice(2);
const prices = parsePrices(readFileSync(pricesPath, "utf8"));
const { cpi, release } = parseCpi(readFileSync(cpiPath, "utf8"));
const res = compute(prices, cpi, inputs, end || null);
const html = renderPage(template, pageData(res, { built: "x", hmrc_file: inputs.hmrc_file, cpi_release: release, dukes_year: inputs.dukes.year }));
process.stdout.write(JSON.stringify({ res, sanity: sanity(res, prices), release, html_ok: html.includes('"latest":"' + res.prices.latest + '"') && !html.includes("/*__DATA__*/") }));
