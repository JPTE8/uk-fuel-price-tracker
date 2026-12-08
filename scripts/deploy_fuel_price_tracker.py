"""Deploy the fuel price tracker to its Netlify site.

VISIBILITY below says what the site should be. "public" since 2026-11-04: the user opened
the site to anyone with the link and confirmed in chat "Yes, keep it public". With
"public" the script deploys and then checks the page answers 200 with the new data
(still noindex). Set VISIBILITY = "private" to bring back the lock gate described next.

What goes up: dashboards/fuel_price_tracker/netlify/ - the page function (serves "/"
from Netlify Blobs or the bundled data), the Tuesday scheduled function
update-tracker (fetches DESNZ + ONS itself), and bundle/ (fixed inputs, latest data,
template) written by build_fuel_price_tracker.py.

    uv run python scripts/deploy_fuel_price_tracker.py

Gate (every run, before anything goes up):
  1. `netlify api getSite`: team login on for ALL deploys (sso_login_context "all")
     or a site password. "non_production" (previews only) is NOT enough.
  2. curl the live URL: must answer 401 (or a redirect to a login page). On a site
     with nothing deployed yet (404), a blank placeholder is deployed first and the
     URL re-checked; the real page goes up only after a 401.
  3. After the deploy, curl again: anything but 401/login means the deploy is
     reported as a failure (exit 2) so the scheduled run flags it.
Exit 0 = deployed (and, if private, still locked); 1 = refused, nothing deployed; 2 = check after deploy failed.

Netlify Free: only the owner can open a private site; colleagues use the Claude artifact.
"""
import json
import shutil
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path

sys.stdout.reconfigure(encoding="utf-8")
ROOT = Path(__file__).resolve().parent.parent
SITE_ID = "b76269c5-219b-4117-b226-845294e01d69"   # ukfuelpricetracker (team jpte8)
URL = "https://ukfuelpricetracker.netlify.app"
PROJECT = ROOT / "dashboards" / "fuel_price_tracker" / "netlify"   # netlify.toml, functions/, public/, bundle/
PLACEHOLDER = ROOT / "dashboards" / "market_dashboard" / "placeholder"
VISIBILITY = "public"   # user's decision 2026-11-04 ("Yes, keep it public"); "private" restores the lock gate
NETLIFY = shutil.which("netlify") or shutil.which("netlify.cmd")


def netlify(*args):
    r = subprocess.run([NETLIFY, *args], capture_output=True, text=True, encoding="utf-8", cwd=PROJECT)
    if r.returncode:
        sys.exit(f"REFUSED: netlify {' '.join(args[:2])} failed: {r.stderr.strip()[:400]}")
    return r.stdout


def http_status():
    class NoRedirect(urllib.request.HTTPRedirectHandler):
        def redirect_request(self, *a, **k):
            return None
    opener = urllib.request.build_opener(NoRedirect)
    try:
        r = opener.open(urllib.request.Request(URL, headers={"User-Agent": "T&E deploy check"}), timeout=30)
        return r.status, ""
    except urllib.error.HTTPError as e:
        return e.code, e.headers.get("Location", "") or ""


def locked(code, loc):
    return code == 401 or (code in (301, 302, 303, 307) and ("login" in loc.lower() or "netlify.com" in loc.lower()))


def main():
    if not NETLIFY:
        sys.exit("REFUSED: netlify CLI not found")
    site = json.loads(netlify("api", "getSite", "--data", json.dumps({"site_id": SITE_ID})))
    ctx, pw = site.get("sso_login_context"), site.get("has_password")
    print(f"site {site.get('name')}: sso_login={site.get('sso_login')} context={ctx} password={pw}; intended: {VISIBILITY}")
    if VISIBILITY == "public":
        return deploy_public()
    if not ((site.get("sso_login") and ctx == "all") or pw):
        print("REFUSED: site is not private for production deploys (needs team login on ALL deploys, or a password). "
              "Set it under Netlify > Project configuration > Access & security > Visitor access.")
        sys.exit(1)
    code, loc = http_status()
    print(f"before deploy: {URL} -> {code} {loc}")
    if code == 404 and not site.get("published_deploy"):
        print("nothing deployed yet: deploying the blank placeholder first")
        netlify("deploy", "--prod", "--dir", str(PLACEHOLDER), "--site", SITE_ID)
        code, loc = http_status()
        print(f"placeholder: {URL} -> {code} {loc}")
    if not locked(code, loc):
        print(f"REFUSED: {URL} answered {code}, not 401/login - the site may be public. Nothing deployed.")
        sys.exit(1)
    if not (PROJECT / "bundle" / "data.mjs").exists() or not (PROJECT / "node_modules" / "@netlify" / "blobs").exists():
        sys.exit("REFUSED: run build_fuel_price_tracker.py, and `npm install` in dashboards/fuel_price_tracker/netlify, first")
    out = netlify("deploy", "--prod", "--dir", "public", "--functions", "functions", "--site", SITE_ID)
    print("\n".join(l for l in out.splitlines() if "URL" in l or "Deploy" in l)[:600])
    code, loc = http_status()
    print(f"after deploy: {URL} -> {code} {loc}")
    if not locked(code, loc):
        print("FAILED: the site answered without a login after the deploy - lock it in the Netlify dashboard now.")
        sys.exit(2)
    print("deployed; site still requires a login")


def check_bundle():
    if not (PROJECT / "bundle" / "data.mjs").exists() or not (PROJECT / "node_modules" / "@netlify" / "blobs").exists():
        sys.exit("REFUSED: run build_fuel_price_tracker.py, and `npm install` in dashboards/fuel_price_tracker/netlify, first")


def deploy_public():
    check_bundle()
    latest = json.loads((ROOT / "data" / "fuel_price_tracker" / "tracker_results.json").read_text())["prices"]["latest"]
    out = netlify("deploy", "--prod", "--dir", "public", "--functions", "functions", "--site", SITE_ID)
    print("\n".join(l for l in out.splitlines() if "URL" in l or "Deploy" in l)[:600])
    req = urllib.request.Request(URL, headers={"User-Agent": "T&E deploy check"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            code, body, robots = r.status, r.read().decode("utf-8", "replace"), r.headers.get("x-robots-tag", "")
    except urllib.error.HTTPError as e:
        code, body, robots = e.code, "", ""
    print(f"after deploy: {URL} -> {code}; x-robots-tag: {robots}")
    # 'id="s3"' = the per-mile race of the story design (since 2026-11-11; was id="mile")
    ok = code == 200 and f'"latest":"{latest}"' in body and "noindex" in robots and 'id="s3"' in body
    if not ok:
        print(f"FAILED: public page does not show the new build (w/c {latest}), the per-mile race section, or noindex")
        sys.exit(2)
    print(f"deployed; public page shows w/c {latest} (noindex)")


if __name__ == "__main__":
    main()
