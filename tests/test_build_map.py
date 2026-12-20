import json
import math
import os
import re
import sys
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import build_datasets
import build_map


class SimplifyTest(unittest.TestCase):
    def test_drops_points_on_a_straight_line_and_keeps_corners(self):
        self.assertEqual(build_map.simplify([(0, 0), (5, 0.1), (10, 0), (10, 10)], 0.5), [(0, 0), (10, 0), (10, 10)])


class StitchTest(unittest.TestCase):
    def test_joins_ways_into_a_closed_ring(self):
        rings = build_map.stitch([[(0, 0), (1, 0)], [(1, 0), (1, 1)], [(1, 1), (0, 0)]])
        self.assertEqual(len(rings), 1)
        self.assertEqual(rings[0][0], rings[0][-1])
        self.assertEqual(len(rings[0]), 4)


class NodePositionTest(unittest.TestCase):
    """The map draws each node at its stored coordinates, so they must be right."""

    # Ferry terminal, port and aerodrome as mapped in OpenStreetMap (December 2026).
    OSM = {'PMT': (-5.8365, 120.5175), 'BTG': (-6.1193, 120.4563), 'ARO': (-6.1784, 120.4385), 'JMP': (-7.0606, 120.6130)}

    def test_nodes_match_openstreetmap_within_one_km(self):
        nodes = {s['kode_simpul']: s for s in build_datasets.SIMPUL_DATA}
        for code, (lat, lon) in self.OSM.items():
            with self.subTest(code):
                s = nodes[code]
                km = math.hypot((s['longitude'] - lon) * build_map.lon_scale(), s['latitude'] - lat) * build_map.KM_PER_DEG
                self.assertLess(km, 1)

    def test_nodes_are_inside_the_map_and_near_the_coast(self):
        with open(build_map.OUT_PATH, encoding='utf-8') as f:
            peta = json.load(f)
        coast = [tuple(map(float, p)) for p in re.findall(r'(-?[\d.]+) (-?[\d.]+)', peta['path'])]
        units_per_km = peta['height'] / (build_map.BOUNDS['lat_max'] - build_map.BOUNDS['lat_min']) / build_map.KM_PER_DEG
        for s in build_datasets.SIMPUL_DATA:
            with self.subTest(s['kode_simpul']):
                x, y = build_map.project(s['longitude'], s['latitude'])
                self.assertTrue(0 < x < peta['width'] and 0 < y < peta['height'])
                self.assertLess(min(math.hypot(x - a, y - b) for a, b in coast) / units_per_km, 2)


if __name__ == '__main__':
    unittest.main()
