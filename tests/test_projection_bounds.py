import math
import unittest

import sw_extract_info as sw


class BoxBody:
    def __init__(self, box):
        self.box = box
        self.calls = 0

    def GetExtremePoint(self, dx, dy, dz):
        self.calls += 1
        point = []
        for index, direction in enumerate((dx, dy, dz)):
            point.append(self.box[index + (3 if direction > 0 else 0)] / 1000.0)
        return (True, *point)


def record(index, body, exact=True):
    value = sw._make_geom_record(index, "body", body.box, [0, 0, 0, 30, 30, 30])
    value["box_source"] = "extreme_points" if exact else "approximate_body_box"
    return value


class ProjectionBoundsTests(unittest.TestCase):
    def test_axis_aligned_views_reuse_exact_geometry_boxes(self):
        bodies = [BoxBody([0, 0, 0, 20, 10, 5]), BoxBody([-2, 3, 1, 8, 12, 4])]
        view = [1, 0, 0, 0, 1, 0, 0, 0, 1]
        bounds = sw.collect_view_projection_bounds(
            bodies, view, extreme_cache={}, entity_records=[record(0, bodies[0]), record(1, bodies[1])])
        self.assertEqual(bounds, [-2, 0, 20, 12])
        self.assertEqual([body.calls for body in bodies], [0, 0])

    def test_inexact_boxes_keep_solidworks_extreme_fallback(self):
        bodies = [BoxBody([0, 0, 0, 20, 10, 5])]
        view = [1, 0, 0, 0, 1, 0, 0, 0, 1]
        bounds = sw.collect_view_projection_bounds(
            bodies, view, entity_records=[record(0, bodies[0], exact=False)])
        self.assertEqual(bounds, [0, 0, 20, 10])
        self.assertEqual(bodies[0].calls, 4)

    def test_rotated_views_share_cached_direction_extrema(self):
        c = math.sqrt(0.5)
        iso = [c, c, 0, -c, c, 0, 0, 0, 1]
        back_iso = [-row for row in iso]
        bodies = [BoxBody([-4, 2, -1, 20, 13, 9]), BoxBody([0, 0, 0, 5, 6, 7])]
        cache = {}
        first = sw.collect_view_projection_bounds(
            bodies, iso, extreme_cache=cache,
            entity_records=[record(0, bodies[0]), record(1, bodies[1])])
        self.assertEqual([body.calls for body in bodies], [4, 0])
        second = sw.collect_view_projection_bounds(
            bodies, iso, extreme_cache=cache,
            entity_records=[record(0, bodies[0]), record(1, bodies[1])])
        third = sw.collect_view_projection_bounds(
            bodies, back_iso, extreme_cache=cache,
            entity_records=[record(0, bodies[0]), record(1, bodies[1])])
        self.assertEqual(first, second)
        self.assertEqual(first, sw.collect_view_projection_bounds([BoxBody(b.box) for b in bodies], iso))
        self.assertEqual([body.calls for body in bodies], [4, 0])
        self.assertAlmostEqual(third[0], -first[2])
        self.assertAlmostEqual(third[2], -first[0])


if __name__ == "__main__":
    unittest.main()
