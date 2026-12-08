"""Council data + map for the fuel price tracker's "Your area" section.

Inputs (data/la_cars/, downloaded 2026-11-09 on the user's request):
  veh0105_cars_2026Q2.csv / veh0142_cars_2026Q2.csv  car rows of DfT VEH0105 / VEH0142 (2026 Q2),
      extracted from the .ods files (columns as published)
  lad24_buc.geojson  ONS Local Authority Districts (May 2024) Boundaries UK BUC (ultra-generalised)
Output: a compact JSON list [code, name, country, private cars, private BEVs, svg path] with the
map pre-projected to SVG coordinates (simple equirectangular, cos(54.5) longitude scale), so the
page needs no map library. Privately kept cars: company cars sit at leasing addresses.
"""
import csv
import json
import math
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
D = ROOT / "data" / "la_cars"
LOWER = ("E06", "E07", "E08", "E09", "W06", "S12", "N09")
W = 520.0          # map width in SVG units
MIN_STEP = 0.7     # drop points closer than this (SVG units)


def _cars():
    a, b = {}, {}
    for r in csv.DictReader(open(D / "veh0105_cars_2026Q2.csv", encoding="utf-8")):
        if r["ONS Code"][:3] in LOWER and r["Fuel"] == "Total" and r["Keepership"] in ("Private", "Total"):
            a.setdefault(r["ONS Code"], {"name": r["ONS Geography"]})[r["Keepership"]] = round(float(r["2026 Q2"]) * 1000)
    for r in csv.DictReader(open(D / "veh0142_cars_2026Q2.csv", encoding="utf-8")):
        if r["ONS Code"][:3] in LOWER and r["Fuel"] == "Battery electric" and r["Keepership"] in ("Private", "Total"):
            b.setdefault(r["ONS Code"], {})[r["Keepership"]] = round(float(r["2026 Q2"]))
    return a, b


def payload():
    a, b = _cars()
    g = json.loads((D / "lad24_buc.geojson").read_text(encoding="utf-8"))
    k = math.cos(math.radians(54.5))
    pts = [(lon * k, -lat) for f in g["features"] for poly in _polys(f["geometry"]) for ring in poly for lon, lat in ring]
    x0, x1 = min(p[0] for p in pts), max(p[0] for p in pts)
    y0, y1 = min(p[1] for p in pts), max(p[1] for p in pts)
    s = W / (x1 - x0)
    country = {"E": "England", "W": "Wales", "S": "Scotland", "N": "Northern Ireland"}
    out = []
    for f in g["features"]:
        code = f["properties"]["LAD24CD"]
        if code not in a:
            continue
        d = []
        for poly in _polys(f["geometry"]):
            for ring in poly:
                xy, last = [], None
                for lon, lat in ring:
                    p = ((lon * k - x0) * s, (-lat - y0) * s)
                    if last is None or abs(p[0] - last[0]) + abs(p[1] - last[1]) >= MIN_STEP:
                        xy.append(p)
                        last = p
                if len(xy) >= 3:
                    d.append("M" + "L".join(f"{x:.1f},{y:.1f}" for x, y in xy) + "Z")
        x, y = a[code], b.get(code, {})
        # [code, name, country, private cars, private BEVs, path, all cars, all BEVs (as registered by DVLA)]
        out.append([code, x["name"], country[code[0]], x["Private"], y.get("Private", 0), "".join(d), x["Total"], y.get("Total", 0)])
    # "proj" = [k, x0, y0, s]: x = (lon * k - x0) * s, y = (-lat - y0) * s (used by lejog_route.py to place the route)
    return {"w": W, "h": round((y1 - y0) * s, 1), "q": "2026 Q2", "proj": [k, x0, y0, s], "areas": sorted(out)}


def _polys(geom):
    return [geom["coordinates"]] if geom["type"] == "Polygon" else geom["coordinates"]


if __name__ == "__main__":
    p = payload()
    print(len(p["areas"]), "areas", p["w"], "x", p["h"], f"{len(json.dumps(p, separators=(',', ':'))) / 1024:.0f} KB")
