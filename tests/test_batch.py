"""Read-only macro protocol tests with synthetic SOLIDWORKS data."""
import struct
import unittest
from unittest.mock import patch

from sw_batch import BatchPart
from sw_extract_info import validate_measurement


def number(n):
    return struct.pack("<i", n)


def string(s):
    raw = s.encode("utf-16-le")
    return number(len(raw)) + raw


identity = ("零件", "", "Default")


def packet(last=1.234567891234567):
    points = [0.] * 18
    points[9], points[13], points[17] = .004, .005, last
    return (b"".join(map(string, identity)) + number(1) + string("实体") +
            number(1) + string("实体") + struct.pack("<18d", *points) +
            number(0) + number(0) + number(123456))


class BatchTests(unittest.TestCase):
    def test_raw_doubles_and_unicode(self):
        body = BatchPart(packet(), identity).visible()[0]
        self.assertEqual(body.Name, "实体")
        self.assertEqual(body.extrema_mm, [0, 0, 0, 4, 5, 1.234567891234567 * 1000])

    def test_no_partial_or_mismatched_read(self):
        for raw in (packet()[:-1], packet() + b"x", packet(float("nan")), packet(float("inf"))):
            with self.assertRaises((ValueError, struct.error)):
                BatchPart(raw, identity)
        with self.assertRaises(ValueError):
            BatchPart(packet(), ("another", "", "Default"))

    def test_projection_rejects_changed_body(self):
        first, second = BatchPart(packet(), identity), BatchPart(packet(), identity)
        second.visible()[0].Name = "replacement"
        with patch("sw_batch.measure", return_value=second):
            with self.assertRaises(ValueError):
                first.project(None, identity, [1,0,0,0,1,0,0,0,1])

    def test_strict_refuses_assemblies_and_missing_bodies(self):
        for kind, count in [(2, 1), (1, 2)]:
            with self.assertRaises(ValueError):
                validate_measurement(dict(visible=count, visibility_status="all", read_errors=[]),
                                     kind, [dict(box_source="extreme_points")],
                                     dict(overall_box_source="visible_body_extreme_points"))
