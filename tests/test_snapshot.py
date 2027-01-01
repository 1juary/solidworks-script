"""Run from the project root via python -B -m unittest discover -s tests."""
import contextlib
import io
import json
import math
import os
from pathlib import Path
import runpy
import tempfile
from types import SimpleNamespace as Obj
import unittest
from unittest.mock import patch

from PIL import Image, ImageDraw
import sw_extract_info as sw
import sw_snapshot as snap

# Reuse the archived geometry suite, replacing only the obsolete directory contract.
ROOT = Path(sw.__file__).parent
with patch.dict(os.environ, SW_EXTRACT_SOURCE=sw.__file__):
    legacy = runpy.run_path(str(ROOT / "0.Archived/tests/test_v8_envelope.py"))


class GeometryTests(legacy["EnvelopeTests"]):
    def test_formal_entry_preserves_output_paths_and_json_contract(self):
        with tempfile.TemporaryDirectory() as directory:
            result = self.run_export(directory)
            self.assertEqual(result["status"], "success", result)
            folder = Path(result["output_dir"])
            self.assertEqual(folder.parent, Path(directory)/"SW_Output"/"integration")
            self.assertTrue(result["output_fallback"])
            self.assertEqual(Path(result["combined_image"]).parent, folder)
            self.assertEqual(result["debug_json"], "")
            self.assertFalse((folder/"debug"/"feature_debug.json").exists())
            timing_keys = set(result["timings"]["phases_ms"])
            self.assertTrue({"connect", "state_capture", "output_setup", "display_preferences",
                             "mass_properties", "geometry_read", "view.Front.switch", "view.Front.projection",
                             "view.Front.screenshot", "view.BackISO.screenshot", "view_restore",
                             "draw_schematic", "compose_panels", "composite_board",
                             "combined_save", "image_archive", "manifest_write"} <= timing_keys)
            self.assertFalse({"feature_envelope", "logical_merge", "axis_analysis",
                              "envelope_grid", "debug_final_write"} & timing_keys)
            self.assertTrue(all(value >= 0 for value in result["timings"]["phases_ms"].values()))
            for field in ("combined_image", "result_json"):
                self.assertTrue(Path(result[field]).is_file())
            self.assertTrue({"title","mass_g","volume_mm3","dim_X","dim_Y","dim_Z",
                             "feature_axis","axis_analysis","script_version"} <= result.keys())
            self.assertEqual(result["dim_Z"], 10)
            self.assertFalse(result["partition_analysis_enabled"])
            self.assertEqual(result["envelope_mode"], "xyz_only")
            self.assertEqual(result["feature_extraction_mode"], "xyz_only_measurement")
            self.assertEqual(result["axis_analysis"]["Z"]["segment_lengths_mm"], [])
            self.assertNotIn("schematic", result["layout"]["rectangles_px"])
            self.assertEqual(result["layout"]["mode"], "eight_views")


class Part:
    GetType = 1
    GetSaveFlag = False
    ActiveView = Obj(Scale2=1., Translation3=Obj(), Orientation3=Obj(ArrayData=[1,0,0,0,1,0,0,0,1]),
                     RotateAboutCenter=lambda *args: None)
    Extension = Obj(CreateMassProperty=lambda: Obj(Mass=.001, Volume=.000001),
                    IsExploded=lambda: (False, ""))
    ConfigurationManager = Obj(ActiveConfiguration=Obj(Name="Default",GetDisplayStates=["Main"]))
    def __init__(self, path):
        self.GetPathName = str(path)
        self.GetTitle = path.name + ".SLDPRT"
        box = [0,0,0,20,20,10]
        self.core = legacy["AccurateBody"]("Core",box,box)
        lens = [2,2,10,12,12,15]
        self.lens = legacy["AccurateBody"]("Lens",lens,lens)

    def GetBodies2(self, kind, visible):
        if kind == 0:
            return [self.core]
        return [] if visible and self.GetSaveFlag else [self.lens]

    def GetPartBox(self, *args):
        return [0,0,0,.02,.02,.015]

    def ShowNamedView2(self,*args):
        pass
    ViewZoomtofit2 = GraphicsRedraw2 = ShowNamedView2


class SnapshotTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.source = self.root/"相机 V1.2.stp"
        self.source.write_bytes(b"unchanged")
        self.model = Part(self.source)

    def export(self, fail=False, fast=False, **options):
        def save(model, path):
            if fail and path.endswith("view_1.png"):
                return False
            im = Image.new("RGB",(480,320),"white")
            ImageDraw.Draw(im).rectangle((60,60,320,240),fill="green")
            im.save(path)
            return True
        stdout = io.StringIO()
        with patch.object(sw,"connect_solidworks",return_value=Obj(ActiveDoc=self.model)), \
             patch.object(sw,"save_current_view_png",save), patch.object(sw.time,"sleep"), \
             contextlib.redirect_stdout(stdout), contextlib.redirect_stderr(io.StringIO()):
            sw.extract_model_data(note="检查镜头", fast=fast, **options)
        result = json.loads(stdout.getvalue())
        self.assertEqual(json.loads(Path(result["result_json"]).read_text("utf-8")),result)
        self.assertFalse(list(Path(result["output_dir"]).rglob("temp_*")))
        return result

    def test_strict_rejects_one_failed_axis_even_with_approximate_box(self):
        with patch.object(self.model.lens, "GetExtremePoint", return_value=(False, 0, 0, 0)):
            failed = self.export(strict=True)
            self.assertEqual(failed["status"], "error")
            self.assertNotIn("dim_X", failed)
            self.assertNotIn("dimensions_mm", failed)
            self.assertNotIn("combined_image", failed)
            self.assertEqual(self.export(fast=True)["snapshot"]["geometry_source"],
                             "document_approximate_box")

    def test_batch_uses_binary_points_and_checks_order(self):
        from sw_batch import BatchBody
        body = BatchBody("part")
        body.extrema_mm = [0, 0, 0, 2.718281828, 4, 5]
        inventory = Obj(GetBodies2=lambda k, visible: [body] if k == 0 else [])
        with patch("sw_batch.measure", return_value=inventory):
            r = self.export(batch=True, measure_only=True)
            self.assertTrue(r["batch"] and r["strict"])
            self.assertEqual(r["dimensions_mm"]["X"], 2.718281828)
            self.assertEqual(r["dim_X"], 2.72)
            body.extrema_mm[0] = 6
            failed = self.export(batch=True, measure_only=True)
            self.assertEqual(failed["status"], "error")
            self.assertNotIn("dimensions_mm", failed)

    def test_com_configuration_property_must_not_be_invoked(self):
        class Dispatch:
            _oleobj_ = object()
            def __call__(self):
                raise RuntimeError("default member")
        manager = Dispatch()
        self.assertIs(snap.read(Obj(ConfigurationManager=manager), "ConfigurationManager"), manager)

    def test_hidden_body_failure_is_out_of_scope(self):
        self.model.GetSaveFlag = True
        with patch.object(self.model.lens, "GetExtremePoint", side_effect=AssertionError), \
             patch.object(self.model, "ShowNamedView2") as switch:
            r = self.export(measure_only=True)
            self.assertTrue(r["strict"])
            self.assertEqual(r["dimensions_mm"], dict(X=20, Y=20, Z=10))
            switch.assert_not_called()

    def test_strict_rejects_unknown_inventory(self):
        with patch.object(self.model, "GetBodies2", side_effect=RuntimeError("busy")):
            r = self.export(strict=True)
        self.assertEqual(r["status"], "error")
        self.assertNotIn("dim_Z", r)

    def test_unknown_mass_is_null_and_does_not_invalidate_dimensions(self):
        self.model.Extension = Obj(CreateMassProperty2=None, IsExploded=lambda: (False, ""))
        r = self.export(fast=True)
        self.assertEqual(r["status"], "success")
        self.assertIsNone(r["mass_g"])
        self.assertIsNone(r["volume_mm3"])
        self.assertEqual(r["mass_properties"]["status"], "unavailable")
        self.assertEqual(r["dim_Z"], 15)

    def test_faded_background_is_temporarily_plain_white_and_restored(self):
        class Scene:
            BackgroundType = 3
            BackgroundTopGradientColor = 16777215
            BackgroundBottomGradientColor = 0

        scene = Scene()
        self.model.ConfigurationManager = Obj(ActiveConfiguration=Obj(
            Name="Default", GetDisplayStates=["Main"], GetScene=lambda: scene))
        result = self.export(fast=True)
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["capture_background"], {
            "original_type": 3, "original_top": 16777215,
            "original_bottom": 0, "applied": True,
        })
        # The document's original scene is restored after capture.
        self.assertEqual((scene.BackgroundType, scene.BackgroundTopGradientColor,
                          scene.BackgroundBottomGradientColor), (3, 16777215, 0))

    def test_arbitrary_start_view_still_produces_fixed_synthesized_back_iso(self):
        # Rolled starting view must not replace the fixed last presentation panel.
        matrix = [-0.749969893, 0.040786293, -0.660213328,
                  0.222565525, 0.955461727, -0.193797513,
                  0.622904284, -0.292283026, -0.725645152,
                  0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0]
        rotations = []
        original = Obj(Scale2=1., Translation3=Obj(), Orientation3=Obj(ArrayData=matrix),
                       RotateAboutCenter=lambda *args: rotations.append(args))
        with patch.object(self.model, "ActiveView", original):
            result = self.export()
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["rear_view_source"], "synthesized_back_iso")
        self.assertIn("BackISO", result["layout"]["rectangles_px"])
        self.assertNotIn("Original", result["layout"]["rectangles_px"])
        self.assertIn("view.BackISO.switch", result["timings"]["phases_ms"])
        self.assertIn("view.BackISO.screenshot", result["timings"]["phases_ms"])
        self.assertNotIn("view.Original.screenshot", result["timings"]["phases_ms"])
        self.assertEqual(len(rotations), 1)
        self.assertEqual(rotations[0][0], 0.0)
        self.assertAlmostEqual(rotations[0][1], math.pi)
        self.assertEqual(result["archived_image_count"], 16)
        archived = os.listdir(result["image_archive_dir"])
        self.assertTrue(any("08_BackISO" in name for name in archived))
        self.assertFalse(any("Original" in name for name in archived))

    def test_fast_hidden_sheet_and_png_fallback(self):
        self.model.GetSaveFlag = True
        with patch.object(self.model, "GetBodies2", wraps=self.model.GetBodies2) as enum:
            result = self.export(fast=True)
        self.assertEqual(enum.call_count, 4)
        self.assertEqual(result["status"], "success")
        self.assertEqual(result["snapshot"]["hidden_names"], ["Lens"])
        self.assertEqual(result["dim_Z"], 10)
        self.assertEqual(result["bmp_views"], [])
        self.assertEqual(result["archived_image_count"], 0)
        self.assertEqual(result["debug_json"], "")
        self.assertTrue(Path(result["combined_image"]).is_file())

    def test_two_exports_and_failure(self):
        first = self.export()
        self.assertEqual(first["status"],"success",first)
        self.assertEqual(first["archived_image_count"],16)
        self.assertEqual(first["snapshot"]["visibility_status"],"all")
        self.assertEqual(first["dim_Z"],15)
        folder = Path(first["output_dir"])
        self.assertEqual(folder.parent,self.root/"SW_Output"/"相机 V1.2")
        saved = {p:p.read_bytes() for p in folder.rglob("*") if p.is_file()}
        self.model.GetSaveFlag = True
        second = self.export()
        self.assertEqual(second["dim_Z"],10)
        state = second["snapshot"]
        self.assertEqual(state["hidden_names"],["Lens"])
        self.assertEqual(state["document_status"],"modified")
        self.assertEqual(state["display_state"],"Main")
        self.assertEqual(state["note"],"检查镜头")
        self.assertIn("部分可见",second["combined_image"])
        self.assertIn("1/2",snap.caption(state,"123"))
        partial = self.export(True)
        self.assertEqual(partial["status"],"partial")
        self.assertEqual(partial["missing_views"],["Front"])
        self.assertFalse(list(Path(partial["image_archive_dir"]).glob("01_*")))
        with patch("sw_board.compose", side_effect=RuntimeError("stop")):
            failed = self.export()
        self.assertEqual(failed["status"],"error")
        self.assertIn("composite_board",failed["timings"]["phases_ms"])
        self.assertEqual(self.source.read_bytes(),b"unchanged")
        for path, data in saved.items():
            self.assertEqual(path.read_bytes(),data)

    def test_experimental_partition_path_remains_explicitly_available(self):
        with patch.dict(sw.CONFIG, {"ENABLE_PARTITION_ANALYSIS": True}):
            result = self.export()
        self.assertEqual(result["status"], "success")
        self.assertTrue(result["partition_analysis_enabled"])
        self.assertTrue(any(result["axis_analysis"][axis]["segment_lengths_mm"]
                            for axis in "XYZ"))
        self.assertTrue(Path(result["debug_json"]).is_file())
        self.assertEqual(result["archived_image_count"], 18)
        self.assertIn("logical_merge", result["timings"]["phases_ms"])

    def test_names(self):
        for a,b in [("Lens 2.8mm.step.SLDPRT","Lens 2.8mm"),("CON.stp","_CON"),
                    ("A:B?C.STEP","A_B_C"),("PCB.2026.RevB.sldasm","PCB.2026.RevB")]:
            self.assertEqual(snap.model_name(a),b)
        self.assertLessEqual(len(snap.model_name("长"*300)),48)

    def test_same_second_and_projects(self):
        state = snap.capture(self.model,"x",1)
        a,b = [snap.start(state,self.root)[0] for _ in range(2)]
        self.assertNotEqual(a,b)
        other = self.root/"other"/self.source.name
        other.parent.mkdir()
        other.touch()
        state = snap.capture(self.model,"x",1,other)
        self.assertEqual(snap.start(state,self.root)[0].parents[2],other.parent)

    def test_imported_step_uses_actual_source_directory(self):
        virtual_dir = self.root/"SolidWorks virtual document"
        virtual_dir.mkdir()
        virtual = virtual_dir/(self.source.name+".SLDPRT")
        self.model.GetPathName = str(virtual)
        state = snap.capture(self.model,"x",1,working_directory=self.root)
        self.assertEqual(state["document_path"],str(virtual))
        self.assertEqual(state["source_file"],str(self.source.resolve()))
        self.assertEqual(state["path_source"],"solidworks_working_directory")
        folder,_,meta = snap.start(state,self.root/"fallback")
        self.assertEqual(folder.parent,self.root/"SW_Output"/"相机 V1.2")
        self.assertIsNone(meta["output_fallback"])

        # If SolidWorks' working directory is unavailable, accept a matching
        # STEP beside the synthetic document path, but never just its name.
        beside_source = virtual_dir/self.source.name
        beside_source.write_bytes(b"original")
        state = snap.capture(self.model,"x",1)
        self.assertEqual(state["source_file"],str(beside_source.resolve()))

    def test_imported_step_is_not_guessed(self):
        virtual_dir = self.root/"virtual"
        virtual_dir.mkdir()
        virtual = virtual_dir/"missing.step.SLDPRT"
        self.model.GetPathName = str(virtual)
        other_dir = self.root/"other working directory"
        other_dir.mkdir()
        state = snap.capture(self.model,"missing.step.SLDPRT",1,working_directory=other_dir)
        self.assertIsNone(state["source_file"])
        self.assertEqual(state["path_source"],"unknown")
        _,_,meta = snap.start(state,self.root/"fallback")
        self.assertIn("无法确认源文件路径",meta["output_fallback"])

    def test_deep_source_folder_keeps_output_beside_source(self):
        deep = self.root/("a"*55)/("b"*35)
        deep.mkdir(parents=True)
        (deep/self.source.name).write_bytes(b"original")
        self.model.GetPathName = str(self.root/"virtual"/(self.source.name+".SLDPRT"))
        state = snap.capture(self.model,"x",1,working_directory=deep)
        folder,filename,meta = snap.start(state,self.root/"fallback")
        self.assertIsNone(meta["output_fallback"])
        self.assertEqual(folder.parents[2],deep)
        self.assertTrue(folder.is_dir())
        self.assertLessEqual(snap._utf16_units(folder)+max(54,snap._utf16_units(filename)),245)

    def test_geometry_reuses_the_already_enumerated_bodies(self):
        with patch.object(self.model,"GetBodies2",wraps=self.model.GetBodies2) as enum:
            read = {}
            bodies = sw.get_part_bodies(self.model,read)
            before = enum.call_count
            overall,records,diagnostics = sw.prepare_model_geometry(
                self.model,1,bodies=bodies,body_read=read)
            self.assertEqual(enum.call_count,before)
            self.assertEqual(len(records),2)
            self.assertEqual(diagnostics["overall_box_source"],"visible_body_extreme_points")
            self.assertEqual(overall,[0,0,0,20,20,15])

    def test_fallback_and_unsaved(self):
        self.model.GetPathName = ""
        state = snap.capture(self.model,"x",1)
        self.assertEqual(state["document_status"],"unsaved")
        self.assertIsNone(state["source_file"])
        state = snap.capture(self.model,"x",1,self.source)
        (self.root/"SW_Output").touch()
        folder,_,meta = snap.start(state,self.root/"fallback")
        self.assertTrue(meta["output_fallback"])
        self.assertEqual(folder.parents[2],self.root/"fallback")
        with self.assertRaises(ValueError):
            snap.capture(self.model,"x",1,self.root/"missing.step")

    def test_unknown_and_assembly(self):
        self.assertEqual(snap.visibility(Obj(),1)["visibility_status"],"unknown")
        parent = Obj(Name2="parent",IsHidden=lambda _:True,IsSuppressed=lambda:False,GetParent=lambda:None)
        child = Obj(Name2="child",IsHidden=lambda _:False,IsSuppressed=lambda:False,GetParent=lambda:parent)
        state = snap.visibility(Obj(GetComponents=lambda _: [parent,child]),2)
        self.assertEqual(state["hidden"],2)

    def test_permission_and_collision(self):
        state = snap.capture(self.model,"x",1)
        first = snap.start(state,self.root)[2]
        with patch.object(snap.uuid,"uuid4",side_effect=[Obj(hex=first["run_id"]),Obj(hex="1234567890")]):
            _,_,second = snap.start(state,self.root)
        self.assertNotEqual(first["run_id"],second["run_id"])
        original = Path.mkdir
        def deny(path,*args,**kwargs):
            if self.root/"SW_Output" in path.parents:
                raise PermissionError("permission denied")
            return original(path,*args,**kwargs)
        with patch.object(Path,"mkdir",deny):
            _,_,third = snap.start(state,self.root/"fallback")
        self.assertIn("permission denied",third["output_fallback"])
