"""Land's End to John o' Groats by main roads, for the tracker's "How far does £X take you?" map.

HAND-KEPT (2026-11-11, user's request: three cars leave Land's End, the map shows how far the money goes).

ROAD_MILES: 837 miles = the fastest road route (A30, M5, M6, A74(M), M73, M80, M9, A9, A99), as given by
  https://landsend-to-johnogroats.co.uk/planning/distance-from-lands-end-to-john-ogroats/ (Google Maps figure).
  The signposts at both ends say 874 miles (the traditional distance; Wikipedia, "Land's End to John o' Groats").
WAYPOINTS: (place name or None, latitude, longitude) along that route. Coordinates are from memory, to about
  0.01 degree: good enough to draw the line on a UK map, NOT survey data. Named points are used for "near X".

Miles along the route = straight-line (great-circle) distance between successive waypoints, scaled by one factor
so the total equals ROAD_MILES. So a place's mileage is approximate (the page says "near").
"""
import math

ROAD_MILES = 837
SOURCE = "Fastest road route (A30, M5, M6, A74(M), M73, M80, M9, A9, A99), 837 miles; the signposts say 874"
CROP_TOP_LAT = 59.45   # the map is cropped here: Orkney stays, Shetland goes, so the route fills the frame

WAYPOINTS = [
    ("Land's End", 50.066, -5.714), ("Penzance", 50.119, -5.537), (None, 50.186, -5.420), ("Redruth", 50.233, -5.226),
    (None, 50.330, -5.050), (None, 50.397, -4.925), ("Bodmin", 50.470, -4.720), (None, 50.560, -4.520),
    ("Launceston", 50.636, -4.360), ("Okehampton", 50.739, -4.004), (None, 50.730, -3.750), ("Exeter", 50.700, -3.490),
    (None, 50.860, -3.380), ("Taunton", 51.015, -3.070), ("Bridgwater", 51.128, -2.990), (None, 51.330, -2.920),
    ("Bristol", 51.500, -2.690), (None, 51.560, -2.560), (None, 51.700, -2.400), ("Gloucester", 51.865, -2.180),
    (None, 52.020, -2.130), ("Worcester", 52.180, -2.170), (None, 52.380, -2.050), ("Birmingham", 52.550, -1.975),
    (None, 52.680, -2.060), ("Stafford", 52.800, -2.110), ("Stoke-on-Trent", 53.010, -2.280), (None, 53.150, -2.370),
    ("Knutsford", 53.300, -2.400), ("Warrington", 53.400, -2.520), (None, 53.580, -2.640), ("Preston", 53.770, -2.640),
    ("Lancaster", 54.060, -2.770), ("Kendal", 54.320, -2.640), (None, 54.440, -2.600), (None, 54.530, -2.680),
    ("Penrith", 54.660, -2.770), ("Carlisle", 54.900, -2.900), ("Gretna", 54.995, -3.065), ("Lockerbie", 55.120, -3.355),
    ("Moffat", 55.310, -3.450), ("Abington", 55.490, -3.690), (None, 55.640, -3.850), ("Hamilton", 55.770, -4.030),
    ("Glasgow", 55.860, -4.090), ("Cumbernauld", 55.945, -3.990), ("Stirling", 56.110, -3.930), ("Dunblane", 56.190, -3.960),
    (None, 56.300, -3.700), ("Perth", 56.400, -3.470), ("Dunkeld", 56.565, -3.585), ("Pitlochry", 56.705, -3.730),
    (None, 56.765, -3.845), (None, 56.840, -4.120), ("Dalwhinnie", 56.935, -4.245), ("Kingussie", 57.080, -4.050),
    ("Aviemore", 57.195, -3.825), (None, 57.320, -3.980), ("Inverness", 57.480, -4.200), (None, 57.600, -4.330),
    ("Alness", 57.695, -4.255), ("Tain", 57.810, -4.055), (None, 57.880, -4.040), ("Golspie", 57.972, -3.977),
    ("Brora", 58.012, -3.853), ("Helmsdale", 58.117, -3.653), ("Dunbeath", 58.250, -3.425), (None, 58.285, -3.365),
    ("Wick", 58.439, -3.093), ("John o' Groats", 58.644, -3.070),
]


def _gc_miles(a, b):
    """Great-circle distance in miles between (lat, lon) pairs (haversine, mean Earth radius 3958.8 miles)."""
    la1, lo1, la2, lo2 = map(math.radians, (a[0], a[1], b[0], b[1]))
    h = math.sin((la2 - la1) / 2) ** 2 + math.cos(la1) * math.cos(la2) * math.sin((lo2 - lo1) / 2) ** 2
    return 2 * 3958.8 * math.asin(math.sqrt(h))


def miles():
    """(scale factor, [miles along the route at each waypoint])."""
    legs = [_gc_miles(WAYPOINTS[i][1:], WAYPOINTS[i + 1][1:]) for i in range(len(WAYPOINTS) - 1)]
    f = ROAD_MILES / sum(legs)
    cum, out = 0.0, [0.0]
    for leg in legs:
        cum += leg * f
        out.append(cum)
    out[-1] = float(ROAD_MILES)
    return f, out


def route(proj):
    """Route for the page, on la_map_payload's map: proj = [k, x0, y0, s] (x = (lon*k - x0)*s, y = (-lat - y0)*s)."""
    k, x0, y0, s = proj
    _, cum = miles()
    pts = [[round((lon * k - x0) * s, 1), round((-lat - y0) * s, 1), round(m, 1), name]
           for (name, lat, lon), m in zip(WAYPOINTS, cum)]
    return {"total": ROAD_MILES, "source": SOURCE, "top": round((-CROP_TOP_LAT - y0) * s, 1), "pts": pts}


if __name__ == "__main__":
    f, cum = miles()
    print(f"{len(WAYPOINTS)} waypoints; road miles / straight-line miles = {f:.3f}")
    for (name, _, _), m in zip(WAYPOINTS, cum):
        if name:
            print(f"  {m:6.0f}  {name}")
