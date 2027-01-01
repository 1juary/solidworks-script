"""One-time offline oracle from the active Python functions; never used by C++ runtime."""
import ast
import json
import math
from pathlib import Path

root = Path(__file__).resolve().parents[2]
source = ast.parse((root / "sw_extract_info.py").read_text(encoding="utf-8"))
namespace = {"math": math, "log_progress": lambda *_: None}
selected = []
for node in source.body:
    if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id in ("CONFIG", "AXES", "AXIS_INDEX") for t in node.targets):
        selected.append(node)
    elif isinstance(node, ast.FunctionDef) and (node.name in ("safe_float", "normalize_box6", "box_min", "box_max", "box_len", "other_axes", "clamp") or 882 <= node.lineno <= 2146):
        selected.append(node)
exec(compile(ast.Module(body=selected, type_ignores=[]), str(root / "sw_extract_info.py"), "exec"), namespace)

cases = {
    "single": ([0,0,0,10,10,10], [[0,0,0,10,10,10]], {}),
    "split": ([0,0,0,20,10,10], [[0,0,0,10,10,10],[10,0,0,20,10,10]], {}),
    "stepped": ([0,0,0,20,10,10], [[0,0,0,12,10,10],[12,2,2,20,8,8]], {}),
    "minor": ([0,0,0,20,10,10], [[0,0,0,18,10,10],[18,4,4,20,6,6]], {}),
    "zero_thickness": ([0,0,0,20,10,10], [[0,0,0,20,10,10],[3,3,5,17,7,5]], {}),
    "four_steps": ([0,0,0,25,12,12], [[0,0,0,5,12,12],[5,1,1,10,11,11],[10,2,2,15,10,10],[15,3,3,20,9,9],[20,4,4,25,8,8]], {}),
    "empty": ([0,0,0,10,10,10], [], {}),
    "partial_read": ([0,0,0,10,10,10], [[0,0,0,10,10,10]], {"errors": ["read failed"]}),
    "extent_mismatch": ([0,0,0,10,10,10], [[1,0,0,10,10,10]], {}),
}

out = Path(__file__).parent / "fixtures"
out.mkdir(exist_ok=True)
for name, (overall, boxes, diagnostics) in cases.items():
    bodies = [{"index": i, "name": f"Body_{i}", "box": box} for i, box in enumerate(boxes)]
    records = [namespace["_make_geom_record"](b["index"], b["name"], b["box"], overall) for b in bodies]
    coverage = namespace["_extent_coverage"]([r["box"] for r in records], overall)
    reason = None
    if not records: reason = "no_supported_visible_bodies"
    elif diagnostics.get("errors") or diagnostics.get("invalid_boxes"): reason = "body_read_incomplete"
    elif not coverage["matches"]: reason = "input_extent_mismatch"
    data = namespace["_build_entity_event_envelope"]([] if reason else records, overall)
    candidate_coverage = None
    if not reason:
        candidate_coverage = namespace["_extent_coverage"]([c["box"] for c in data["grid_cells"]], overall)
        if data["grid_fallback"] or not candidate_coverage["matches"]:
            reason = "grid_no_occupied_cells" if data["grid_fallback"] else "simplified_extent_mismatch"
            data = namespace["_build_entity_event_envelope"]([], overall)
    data.update(entity_records=records, entity_count=len(records), body_count=len(records),
                envelope_mode="overall_fallback" if reason else "feature", extraction_mode="SAFE_ENVELOPE_V8",
                geometry_diagnostics={"body_read": diagnostics, "input_coverage": coverage,
                                      "candidate_coverage": candidate_coverage, "fallback_reason": reason})
    (out / f"{name}.json").write_text(json.dumps({"overall": overall, "bodies": bodies, "diagnostics": diagnostics, "expected": data}, indent=2), encoding="utf-8")
    print(name, data["envelope_mode"], data["feature_axis"])
