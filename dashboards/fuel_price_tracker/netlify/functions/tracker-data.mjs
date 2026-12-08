// Serves the newest tracker numbers as a script, for pages hosted elsewhere (the T&E website):
//   <script src="https://ukfuelpricetracker.netlify.app/tracker.js"></script>
// It sets window.TRACKER_DATA, exactly what the hosted tracker.js file holds, so the T&E page updates itself every
// Tuesday with no upload. Same data choice as page.mjs: the last scheduled run (Netlify Blobs) or the data bundled at
// the last laptop deploy, whichever reaches the later DESNZ week.
// Cached for 15 minutes at the CDN, so visitors to the T&E page do not each trigger a function run.
import { getStore } from "@netlify/blobs";
import bundled from "../bundle/data.mjs";

export default async () => {
  let data = bundled;
  try {
    const s = await getStore("fuel-tracker").get("data", { type: "json" });
    if (s && s.running && s.segments && (s.prices.latest > bundled.prices.latest ||
              (s.prices.latest === bundled.prices.latest && s.meta.built > bundled.meta.built))) data = s;
  } catch (e) {
    console.log("blob read failed, serving bundled data: " + e.message);
  }
  const body = "/* UK fuel price tracker numbers, week of " + data.prices.latest + ". Updated every Tuesday. */\n" +
    "window.TRACKER_DATA = " + JSON.stringify(data).replace(/<\//g, "<\\/") + ";\n";
  return new Response(body, {
    headers: {
      "content-type": "application/javascript; charset=utf-8",
      "cache-control": "public, max-age=900, s-maxage=900",
      "access-control-allow-origin": "*",
    },
  });
};

export const config = { path: "/tracker.js" };
