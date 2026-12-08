// Serves the tracker at "/": the page template filled with the newest data, either
// the last scheduled run (Netlify Blobs) or the data bundled at the last laptop
// deploy, whichever reaches the later DESNZ week (ties: the later build).
// The whole site sits behind Netlify team login (checked by deploy_fuel_price_tracker.py).
import { getStore } from "@netlify/blobs";
import template from "../bundle/template.mjs";
import bundled from "../bundle/data.mjs";
import { renderPage } from "../lib/core.mjs";

export default async () => {
  let data = bundled;
  try {
    const s = await getStore("fuel-tracker").get("data", { type: "json" });
    // a stored run from before the page gained a section (no running costs or car types) is never served
    if (s && s.running && s.segments && (s.prices.latest > bundled.prices.latest ||
              (s.prices.latest === bundled.prices.latest && s.meta.built > bundled.meta.built))) data = s;
  } catch (e) {
    console.log("blob read failed, serving bundled data: " + e.message);
  }
  return new Response(renderPage(template, data), {
    headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-store", "x-robots-tag": "noindex, nofollow" },
  });
};

export const config = { path: "/" };
