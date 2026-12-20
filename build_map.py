"""Build data/peta_selayar.json: the coastline drawn in the dashboard header.

Run only when the coastline needs refreshing: python3 build_map.py
Source: OpenStreetMap (ODbL), natural=coastline ways via the Overpass API.
"""
import json
import math
import os
import urllib.parse
import urllib.request

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_PATH = os.path.join(BASE_DIR, 'data', 'peta_selayar.json')
OVERPASS_URL = 'https://overpass-api.de/api/interpreter'

# Map frame in degrees. The north edge leaves out the islands off Bira (Bulukumba).
BOUNDS = {'lon_min': 120.14, 'lon_max': 121.90, 'lat_min': -7.54, 'lat_max': -5.70}
HEIGHT = 1000
KM_PER_DEG = 111.2
MIN_AREA_KM2 = 0.04
TOLERANCE = 0.8  # in map units; the map is drawn at roughly half a pixel per unit


def lon_scale():
    """Width of one degree of longitude relative to one degree of latitude at the middle of the map."""
    return math.cos(math.radians((BOUNDS['lat_min'] + BOUNDS['lat_max']) / 2))


def project(lon, lat):
    """Equirectangular projection into map units, origin at the top left."""
    unit = HEIGHT / (BOUNDS['lat_max'] - BOUNDS['lat_min'])
    return (lon - BOUNDS['lon_min']) * lon_scale() * unit, (BOUNDS['lat_max'] - lat) * unit


def stitch(ways):
    """Join coastline ways end to start into closed rings; ways that never close are dropped."""
    starts = {w[0]: w for w in ways if w[0] != w[-1]}
    rings = [w for w in ways if w[0] == w[-1]]
    while starts:
        _, ring = starts.popitem()
        ring = list(ring)
        while ring[0] != ring[-1] and ring[-1] in starts:
            ring += starts.pop(ring[-1])[1:]
        # A chain started in the middle may be continued by one already collected at its head.
        if ring[0] == ring[-1]:
            rings.append(ring)
    return rings


def area_km2(ring):
    twice = sum(x1 * y2 - x2 * y1 for (x1, y1), (x2, y2) in zip(ring, ring[1:]))
    return abs(twice) / 2 * KM_PER_DEG ** 2 * lon_scale()


def simplify(points, tolerance):
    """Douglas-Peucker on a polyline, iterative so long coastlines do not hit the recursion limit."""
    keep = {0, len(points) - 1}
    stack = [(0, len(points) - 1)]
    while stack:
        a, b = stack.pop()
        (x1, y1), (x2, y2) = points[a], points[b]
        length = math.hypot(x2 - x1, y2 - y1)
        far, index = 0, None
        for i in range(a + 1, b):
            x, y = points[i]
            d = abs((x2 - x1) * (y1 - y) - (x1 - x) * (y2 - y1)) / length if length else math.hypot(x - x1, y - y1)
            if d > far:
                far, index = d, i
        if index is not None and far > tolerance:
            keep.add(index)
            stack += [(a, index), (index, b)]
    return [points[i] for i in sorted(keep)]


def build(ways):
    rings = [r for r in stitch(ways) if area_km2(r) >= MIN_AREA_KM2 and max(lat for _, lat in r) < BOUNDS['lat_max']]
    rings.sort(key=area_km2, reverse=True)
    parts = []
    for ring in rings:
        points = simplify([project(*p) for p in ring], TOLERANCE)
        if len(points) >= 4:
            parts.append('M' + 'L'.join(f'{x:.1f} {y:.1f}' for x, y in points[:-1]) + 'Z')
    return {
        'sumber': 'OpenStreetMap contributors (ODbL)',
        'bounds': BOUNDS,
        'width': round(project(BOUNDS['lon_max'], 0)[0], 1),
        'height': HEIGHT,
        'path': ''.join(parts),
    }


def fetch_ways():
    b = BOUNDS
    query = (f'[out:json][timeout:90];way["natural"="coastline"]'
             f'({b["lat_min"]},{b["lon_min"]},{b["lat_max"]},{b["lon_max"]});out geom;')
    req = urllib.request.Request(OVERPASS_URL, data=urllib.parse.urlencode({'data': query}).encode(),
                                 headers={'User-Agent': 'coastline-fetch/1.0', 'Accept': 'application/json'})
    with urllib.request.urlopen(req, timeout=120) as res:
        elements = json.load(res)['elements']
    return [[(p['lon'], p['lat']) for p in e['geometry']] for e in elements]


if __name__ == '__main__':
    result = build(fetch_ways())
    with open(OUT_PATH, 'w', encoding='utf-8') as f:
        json.dump(result, f, ensure_ascii=False)
    print(f"[OK] {os.path.relpath(OUT_PATH, BASE_DIR)} ({os.path.getsize(OUT_PATH) / 1024:.0f} KB)")
