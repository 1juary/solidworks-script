import random
import unittest
from unittest import mock

import sw_extract_info as sw


def reference_build_logical_entities(entity_records, overall_box_mm):
    """Original full-rescan implementation used as a differential oracle."""
    groups = []
    for r in entity_records:
        groups.append({
            "box": list(r["box"]),
            "members": list(r.get("member_entity_indices", [r["entity_index"]])),
            "names": [r.get("name", "")],
            "merge_history": [],
        })
    for _ in range(max(1, int(sw.CONFIG["LOGICAL_MERGE_MAX_PASSES"]))):
        best_pair = None
        best_info = None
        for i in range(len(groups)):
            ga = sw._make_geom_record(i, "", groups[i]["box"], overall_box_mm,
                                      groups[i]["members"], "logical_temp")
            for j in range(i + 1, len(groups)):
                gb = sw._make_geom_record(j, "", groups[j]["box"], overall_box_mm,
                                          groups[j]["members"], "logical_temp")
                info = sw._logical_merge_test(ga, gb, overall_box_mm)
                if info is not None and (best_info is None or info["score"] > best_info["score"]):
                    best_pair, best_info = (i, j), info
        if best_pair is None:
            break
        i, j = best_pair
        a, b = groups[i], groups[j]
        groups[i] = {
            "box": sw._union_box(a["box"], b["box"]),
            "members": sorted(set(a["members"]) | set(b["members"])),
            "names": list(a["names"]) + list(b["names"]),
            "merge_history": list(a["merge_history"]) + list(b["merge_history"]) + [{
                "members_a": list(a["members"]), "members_b": list(b["members"]), **best_info,
            }],
        }
        groups.pop(j)
    logical = []
    for li, group in enumerate(groups):
        names = [n for n in group["names"] if n]
        record = sw._make_geom_record(
            li, names[0] if len(names) == 1 else "LogicalEntity_%s" % li,
            group["box"], overall_box_mm, group["members"], "logical")
        record["merge_history"] = group["merge_history"]
        record["source_body_count"] = len(group["members"])
        logical.append(record)
    return logical


class LogicalMergeTests(unittest.TestCase):
    def test_incremental_cache_matches_full_rescan(self):
        rng = random.Random(20270101)
        overall = [0.0, 0.0, 0.0, 120.0, 120.0, 120.0]
        for case in range(24):
            boxes = []
            for part in range(7):
                origin = [rng.uniform(-10, 90), rng.uniform(-10, 90), rng.uniform(-10, 90)]
                size = [rng.uniform(5, 24), rng.uniform(5, 24), rng.uniform(5, 24)]
                axis = rng.randrange(3)
                pieces = rng.randint(2, 4)
                total = rng.uniform(12, 55)
                cuts = sorted(rng.uniform(0, total) for _ in range(pieces - 1))
                paths = [0.0] + cuts + [total]
                for low, high in zip(paths, paths[1:]):
                    box = [origin[i] for i in range(3)] + [origin[i] + size[i] for i in range(3)]
                    box[axis] = origin[axis] + low
                    box[axis + 3] = origin[axis] + high
                    boxes.append(box)
            records = [sw._make_geom_record(i, "body_%d" % i, box, overall)
                       for i, box in enumerate(boxes)]
            expected = reference_build_logical_entities(records, overall)
            with mock.patch.object(sw, "log_progress"):
                actual = sw.build_logical_entities(records, overall)
            self.assertEqual(len(actual), len(expected), "case %d" % case)
            for got, wanted in zip(actual, expected):
                for field in ("box", "member_entity_indices", "name", "merge_history",
                              "source_body_count"):
                    self.assertEqual(got[field], wanted[field], "case %d field %s" % (case, field))

    def test_single_and_empty_inputs_remain_supported(self):
        overall = [0, 0, 0, 20, 20, 10]
        self.assertEqual(sw.build_logical_entities([], overall), [])
        record = sw._make_geom_record(0, "block", overall, overall)
        with mock.patch.object(sw, "log_progress"):
            merged = sw.build_logical_entities([record], overall)
        self.assertEqual(len(merged), 1)
        self.assertEqual(merged[0]["box"], overall)


if __name__ == "__main__":
    unittest.main()
