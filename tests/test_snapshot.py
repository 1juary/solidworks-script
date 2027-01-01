"""Run from the project root via python -B -m unittest discover -s tests."""
import contextlib
import io
import json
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
            self.assertEqual(Path(result["debug_json"]).parent, folder/"debug")
            timing_keys = set(result["timings"]["phases_ms"])
            self.assertTrue({"connect", "state_capture", "output_setup", "display_preferences",
                             "mass_properties", "geometry_read", "feature_envelope",
                             "logical_merge", "core_attribution", "axis_analysis",
                             "envelope_grid", "view.Front.switch", "view.Front.projection",
                             "view.Front.screenshot", "view.BackISO.screenshot", "view_restore",
                             "draw_schematic", "compose_panels", "composite_board",
                             "combined_save", "image_archive", "debug_final_write",
                             "manifest_write"} <= timing_keys)
            self.assertTrue(all(value >= 0 for value in result["timings"]["phases_ms"].values()))
            for field in ("debug_json", "combined_image", "result_json"):
                self.assertTrue(Path(result[field]).is_file())
            self.assertTrue({"title","mass_g","volume_mm3","dim_X","dim_Y","dim_Z",
                             "feature_axis","axis_analysis","script_version"} <= result.keys())
            self.assertEqual(result["dim_Z"], 10)


class Part:
    GetType = 1
    GetSaveFlag = False
    ActiveView = Obj(Orientation3=Obj(ArrayData=[1,0,0,0,1,0,0,0,1]),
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

    def export(self, fail=False):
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
            sw.extract_model_data(note="检查镜头")
        result = json.loads(stdout.getvalue())
        self.assertEqual(json.loads(Path(result["result_json"]).read_text("utf-8")),result)
        self.assertFalse(list(Path(result["output_dir"]).rglob("temp_*")))
        return result

    def test_two_exports_and_failure(self):
        first = self.export()
        self.assertEqual(first["status"],"success",first)
        self.assertEqual(first["archived_image_count"],18)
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
        with patch.object(sw,"draw_feature_envelope_schematic",side_effect=RuntimeError("stop")):
            failed = self.export()
        self.assertEqual(failed["status"],"error")
        self.assertIn("draw_schematic",failed["timings"]["phases_ms"])
        self.assertEqual(self.source.read_bytes(),b"unchanged")
        for path, data in saved.items():
            self.assertEqual(path.read_bytes(),data)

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
