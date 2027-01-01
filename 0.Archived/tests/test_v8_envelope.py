"""Offline regressions: no SolidWorks connection or generated COM cache needed."""
import ast
import json
import math
import os
from pathlib import Path
import sys
import tempfile
import contextlib
import io
import traceback
from types import SimpleNamespace
import unittest
from unittest import mock
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / os.environ.get('SW_EXTRACT_SOURCE', os.environ.get('V8_SOURCE', 'sw_extract_info.py'))


def load_functions():
    tree = ast.parse(SOURCE.read_text(encoding='utf-8-sig'))
    nodes = [n for n in tree.body if isinstance(n, ast.FunctionDef) or (
        isinstance(n, ast.Assign) and any(isinstance(t, ast.Name) and
        t.id in ('CONFIG', 'AXES', 'AXIS_INDEX') for t in n.targets))]
    ns = dict(math=math, json=json, os=os, sys=sys, Image=Image,
              ImageDraw=ImageDraw, ImageFont=ImageFont)
    exec(compile(ast.Module(body=nodes, type_ignores=[]), str(SOURCE), 'exec'), ns)
    ns['log_progress'] = lambda *args: None
    return ns


class Body:
    def __init__(self, name, box):
        self.Name = name
        self.box = box
    def GetBodyBox(self):
        return [v / 1000 for v in self.box]


class Part:
    def __init__(self, solids, sheets=()):
        self.solids, self.sheets = solids, sheets
    def GetBodies2(self, kind, visible):
        assert visible is True
        return self.solids if kind == 0 else self.sheets


class AccurateBody(Body):
    def __init__(self, name, approximate, exact):
        super().__init__(name, approximate)
        self.exact = exact
    def GetExtremePoint(self, dx, dy, dz):
        p = [self.exact[i + (3 if direction > 0 else 0)] / 1000
             for i, direction in enumerate((dx, dy, dz))]
        return (True, *p)


class EnvelopeTests(unittest.TestCase):
    def setUp(self):
        self.n = load_functions()

    def run_export(self, folder, fail_final_debug=False):
        box = [0,0,0,20,20,10]
        class Document(Part):
            GetTitle = 'integration.sldprt'
            GetType = 1
            ActiveView = SimpleNamespace(Scale2=1., Translation3=SimpleNamespace(),
                Orientation3=SimpleNamespace(ArrayData=[1,0,0,0,1,0,0,0,1]),
                RotateAboutCenter=lambda *args: None)
            Extension = SimpleNamespace(CreateMassProperty=lambda: SimpleNamespace(Mass=0.001,Volume=0.000001))
            def GetPartBox(self, ignored):
                return [v/1000 for v in box]
            def ShowNamedView2(self,*args):
                pass
            def ViewZoomtofit2(self):
                pass
            def GraphicsRedraw2(self):
                pass
        app = SimpleNamespace(ActiveDoc=Document([AccurateBody('core',box,box)]),
                              SetUserPreferenceIntegerValue=lambda *args: None)
        def save_view(model,path):
            im=Image.new('RGB',(640,400),'white')
            ImageDraw.Draw(im).rectangle((210,90,430,310),fill='green')
            im.save(path)
            return True
        self.n.update(__file__=str(Path(folder)/'sw_extract_info.py'),
                      connect_solidworks=lambda:app,save_current_view_png=save_view,
                      time=SimpleNamespace(sleep=lambda seconds:None),traceback=traceback)
        if fail_final_debug:
            writer = self.n['create_debug_json']
            calls = []
            def failing_writer(*args):
                calls.append(True)
                if len(calls)>1:
                    raise OSError('diagnostic file locked')
                return writer(*args)
            self.n['create_debug_json'] = failing_writer
        output=io.StringIO()
        with contextlib.redirect_stdout(output):
            self.n['extract_model_data']()
        return json.loads(output.getvalue())

    @unittest.skipUnless(SOURCE.name == 'sw_extract_info.py', 'formal entry integration')
    def test_formal_entry_preserves_output_paths_and_json_contract(self):
        with tempfile.TemporaryDirectory() as folder:
            result=self.run_export(folder)
            self.assertEqual(result['status'],'success',result)
            self.assertEqual(Path(result['combined_image']).parent,Path(folder)/'output_images')
            self.assertEqual(Path(result['debug_json']).parent,Path(folder)/'output_debug')
            self.assertTrue(Path(result['combined_image']).is_file())
            self.assertTrue(Path(result['debug_json']).is_file())
            self.assertTrue({'title','mass_g','volume_mm3','dim_X','dim_Y','dim_Z',
                             'feature_axis','axis_analysis','script_version'} <= result.keys())
            self.assertEqual(result['dim_Z'],10)

    @unittest.skipUnless(SOURCE.name == 'sw_extract_info.py', 'formal entry integration')
    def test_final_debug_failure_does_not_invalidate_generated_image(self):
        with tempfile.TemporaryDirectory() as folder:
            result=self.run_export(folder,fail_final_debug=True)
            self.assertEqual(result['status'],'success',result)
            self.assertTrue(Path(result['combined_image']).is_file())

    @unittest.skipUnless(SOURCE.name == 'sw_extract_info.py', 'formal entry hardening')
    def test_failed_debug_write_preserves_previous_file(self):
        box=[0,0,0,20,20,10]
        result=self.n['extract_entity_event_envelope'](Part([Body('core',box)]),box)
        with tempfile.TemporaryDirectory() as folder:
            path=Path(folder)/'debug.json'
            path.write_text('{"previous":true}',encoding='utf-8')
            with mock.patch.object(json,'dump',side_effect=OSError('disk full')):
                with self.assertRaises(OSError):
                    self.n['create_debug_json'](str(path),'test',box,result)
            self.assertEqual(json.loads(path.read_text(encoding='utf-8')),{'previous':True})
            self.assertEqual([p.name for p in Path(folder).iterdir()],['debug.json'])

    def test_reads_visible_sheet_bodies_alongside_solids(self):
        solid = Body('board', [0, 0, 0, 20, 20, 1])
        sheet = Body('lens', [3, 3, 1, 17, 17, 15])
        bodies = self.n['get_part_bodies'](Part([solid], [sheet]))
        self.assertEqual(bodies, [solid, sheet])

    def test_recorded_missing_lens_uses_overall_envelope(self):
        d = json.loads((ROOT / 'tests/fixtures/camera_missing_lens.json').read_text(encoding='utf-8'))
        part = Part([Body(r['name'], r['box_mm']) for r in d['visible_entities']])
        result = self.n['extract_entity_event_envelope'](part, d['overall_box_mm'])
        self.assertEqual(len(result['grid_cells']), 1)
        self.assertEqual(result['grid_cells'][0]['box'], d['overall_box_mm'])
        self.assertEqual(result['body_count'], 29)
        self.assertEqual(result['geometry_diagnostics']['fallback_reason'], 'input_extent_mismatch')

    def test_complete_simple_solid_keeps_feature_path(self):
        box = [0, 0, 0, 20, 20, 10]
        result = self.n['extract_entity_event_envelope'](Part([Body('block', box)]), box)
        self.assertEqual(result.get('envelope_mode'), 'feature')
        self.assertEqual(result['grid_cells'][0]['box'], box)

    def test_unavailable_api_has_explicit_fallback(self):
        result = self.n['extract_entity_event_envelope'](object(), [0, 0, 0, 20, 20, 10])
        self.assertEqual(result.get('envelope_mode'), 'overall_fallback')
        self.assertTrue(result['geometry_diagnostics']['body_read']['errors'])

    def test_partial_read_failure_does_not_claim_complete_geometry(self):
        class BrokenSheets(Part):
            def GetBodies2(self, kind, visible):
                if kind == 1:
                    raise RuntimeError('sheet query failed')
                return super().GetBodies2(kind, visible)
        box = [0, 0, 0, 20, 20, 10]
        result = self.n['extract_entity_event_envelope'](BrokenSheets([Body('block', box)]), box)
        self.assertEqual(result['geometry_diagnostics']['fallback_reason'], 'body_read_incomplete')
        self.assertEqual(result['body_count'], 1)

    def test_simplification_cannot_drop_large_depth_extent(self):
        box = [0, 0, 0, 20, 20, 15]
        part = Part([Body('core', [0, 0, 0, 20, 20, 10]),
                     Body('narrow_tip', [5, 5, 10, 6, 6, 15])])
        result = self.n['extract_entity_event_envelope'](part, box)
        self.assertEqual(result['geometry_diagnostics']['fallback_reason'], 'simplified_extent_mismatch')
        self.assertEqual(result['grid_cells'][0]['box'], box)

    def test_invalid_box_is_reported_even_when_other_body_spans_model(self):
        box = [0, 0, 0, 20, 20, 10]
        part = Part([Body('core', box), Body('invalid', [float('nan')] * 6)])
        result = self.n['extract_entity_event_envelope'](part, box)
        self.assertEqual(result['geometry_diagnostics']['fallback_reason'], 'body_read_incomplete')
        self.assertEqual(result['geometry_diagnostics']['body_read']['invalid_boxes'], [1])

    def test_complete_sheet_geometry_and_debug_roundtrip(self):
        box = [0, 0, 0, 20, 20, 10]
        result = self.n['extract_entity_event_envelope'](Part([], [Body('surface_shell', box)]), box)
        self.assertEqual(result['envelope_mode'], 'feature')
        self.assertEqual(result['geometry_diagnostics']['body_read']['sheet_count'], 1)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / 'debug.json'
            self.n['create_debug_json'](str(path), 'test', box, result)
            debug = json.loads(path.read_text(encoding='utf-8'))
        self.assertEqual(debug['visible_entities'][0]['body_type'], 'sheet')
        self.assertEqual(debug['algorithm'], 'SAFE_ENVELOPE_V8')

    def test_missing_body_stays_hidden_when_visible_query_is_empty(self):
        class EmptyPart(Part):
            Body = Body('hidden', [0, 0, 0, 20, 20, 10])
        self.assertEqual(self.n['get_part_bodies'](EmptyPart([])), [])

    def test_projection_is_uniform_and_independent_of_partial_grid(self):
        box = [0, 0, 0, 23, 21, 20]
        vm = [0, 0, 1, 0, 1, 0, -1, 0, 0]
        data = {'grid_cells': [{'box': [0, 0, 0, 23, 21, 3.8]}]}
        fn = self.n['_make_overlay_projector_to_model_bbox']
        p, _ = fn(box, data, (0, 0, 200, 210), vm)
        origin = p(0, 0, 0)
        sy = abs(p(0, 1, 0)[1] - origin[1])
        sz = abs(p(0, 0, 1)[0] - origin[0])
        self.assertAlmostEqual(sy, 10)
        self.assertAlmostEqual(sz, 10)
        full, _ = fn(box, {'grid_cells': [{'box': box}]}, (0, 0, 200, 210), vm)
        self.assertEqual(p(0, 4, 2), full(0, 4, 2))

    def test_colored_model_detected_and_separate_axis_ignored(self):
        im = Image.new('RGB', (600, 400), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((180, 80, 420, 320), fill=(0, 180, 0))
        draw.line((20, 350, 20, 380), fill='blue', width=2)
        draw.line((20, 380, 50, 380), fill='red', width=2)
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertIsNotNone(box)
        self.assertGreater(box[0], 160)
        self.assertLess(box[0], 190)
        self.assertLess(box[3], 340)

    def test_blank_image_does_not_produce_overlay_target(self):
        self.assertIsNone(self.n['_detect_model_bbox_for_overlay'](Image.new('RGB', (600, 400), 'white')))

    def test_separate_small_geometry_is_not_discarded_as_noise(self):
        im = Image.new('RGB', (600, 400), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((150, 100, 350, 300), fill=(130, 130, 130))
        draw.rectangle((450, 190, 470, 210), fill=(130, 130, 130))
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertGreaterEqual(box[2], 470)

    def test_zero_thickness_surfaces_report_grid_fallback(self):
        box = [0, 0, 0, 20, 20, 10]
        part = Part([], [Body('sheet_a', [0, 0, 0, 20, 20, 0]),
                         Body('sheet_b', [0, 0, 10, 20, 20, 10])])
        result = self.n['extract_entity_event_envelope'](part, box)
        self.assertEqual(result['envelope_mode'], 'overall_fallback')
        self.assertEqual(result['geometry_diagnostics']['fallback_reason'], 'grid_no_occupied_cells')

    def test_dimension_text_ink_stays_inside_label_rectangle(self):
        im = Image.new('RGB', (600, 400), 'white')
        actual = ImageDraw.Draw(im)
        calls = []
        class TrackingDraw:
            def __getattr__(self, name):
                return getattr(actual, name)
            def text(self, xy, text, **kwargs):
                calls.append(actual.textbbox(xy, text, font=kwargs['font'], anchor=kwargs.get('anchor')))
                actual.text(xy, text, **kwargs)
        rect = self.n['draw_dynamic_dimension'](
            TrackingDraw(), lambda x, y, z: (x, y), (250, 150),
            (200, 300, 0), (300, 300, 0), 'Z: 20.18 mm', (45, 95, 220),
            self.n['load_font'](24), 2, 75, img_w=600, img_h=400)
        self.assertLessEqual(calls[0][3], rect[3])

    def test_extreme_points_replace_inflated_sheet_box(self):
        exact = [0, 0, 0, 20, 21, 18]
        body = AccurateBody('trimmed_sheet', [-5, -5, -5, 30, 30, 30], exact)
        result = self.n['extract_entity_records'](Part([], [body]), body.box)
        self.assertEqual(result[0]['box'], exact)
        self.assertEqual(result[0]['box_source'], 'extreme_points')

    def test_overall_box_uses_all_exact_bodies_not_approximate_part_box(self):
        self.assertIn('prepare_model_geometry', self.n)
        exact = [0, 0, 0, 20, 21, 18]
        class ApproxPart(Part):
            def GetPartBox(self, ignored):
                return [-0.005, -0.005, -0.005, 0.030, 0.030, 0.030]
        part = ApproxPart([], [AccurateBody('trimmed_sheet', [-5]*3+[30]*3, exact)])
        overall, records, diagnostics = self.n['prepare_model_geometry'](part, 1)
        self.assertEqual(overall, exact)
        self.assertEqual(diagnostics['overall_box_source'], 'visible_body_extreme_points')

    def test_small_blue_coordinate_triad_far_below_model_is_ignored(self):
        im = Image.new('RGB', (1565, 936), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((590, 195, 1020, 695), fill='green')
        draw.line((1060, 800, 1060, 840, 1070, 840), fill='blue', width=2)
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertLess(box[3], 720)

    def test_blue_coordinate_marker_at_middle_right_is_ignored(self):
        im = Image.new('RGB', (600, 400), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((150, 100, 450, 300), fill='green')
        draw.line((570, 190, 590, 190), fill='blue', width=2)
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertLess(box[2], 470)

    def test_solid_blue_small_part_outside_main_region_is_preserved(self):
        im = Image.new('RGB', (600, 400), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((150,70,350,270), fill=(130,130,130))
        draw.rectangle((450,340,470,360), fill='blue')
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertGreaterEqual(box[2], 470)
        self.assertGreaterEqual(box[3], 360)

    def test_compact_blue_arrow_at_edge_is_ignored(self):
        im = Image.new('RGB', (720,430), 'white')
        draw = ImageDraw.Draw(im)
        draw.rectangle((155,51,564,371),fill='green')
        draw.rectangle((698,195,709,198),fill='blue')
        box = self.n['_detect_model_bbox_for_overlay'](im)
        self.assertLess(box[2], 580)

    def test_projector_can_use_true_silhouette_reference(self):
        self.assertIn('collect_view_projection_bounds', self.n)
        vm = [1, 0, 0, 0, 1, 0, 0, 0, 1]
        body = AccurateBody('box', [0]*3+[30]*3, [0, 0, 0, 20, 10, 5])
        bounds = self.n['collect_view_projection_bounds']([body], vm)
        self.assertEqual(bounds, [0, 0, 20, 10])
        project, _ = self.n['_make_overlay_projector_to_model_bbox'](
            [-10,-10,-10,30,30,30], {}, (100,100,300,200), vm, projection_bounds=bounds)
        self.assertEqual(project(0, 0, 0), (100, 200))
        self.assertEqual(project(20, 10, 5), (300, 100))

    def test_rotated_projection_bounds_match_rotated_corners(self):
        c = math.sqrt(0.5)
        vm = [c,c,0,-c,c,0,0,0,1]
        exact = [-4,2,-1,20,13,9]
        bounds = self.n['collect_view_projection_bounds']([AccurateBody('box', exact, exact)], vm)
        projected = [(c*x-c*y,c*x+c*y) for x in (-4,20) for y in (2,13)]
        expected = [min(p[0] for p in projected),min(p[1] for p in projected),
                    max(p[0] for p in projected),max(p[1] for p in projected)]
        for actual, target in zip(bounds, expected):
            self.assertAlmostEqual(actual, target)

    def test_one_failed_extreme_direction_uses_approximate_fallback(self):
        class PartialBody(AccurateBody):
            def GetExtremePoint(self, dx, dy, dz):
                if dx > 0:
                    return (False,0,0,0)
                return super().GetExtremePoint(dx,dy,dz)
        body = PartialBody('partial', [-5,-5,-5,30,30,30], [0,0,0,20,21,18])
        records = self.n['extract_entity_records'](Part([body]), body.box)
        self.assertEqual(records[0]['box'], body.box)
        self.assertEqual(records[0]['box_source'], 'approximate_body_box')
        self.assertIsNone(self.n['collect_view_projection_bounds']([body], [1,0,0,0,1,0,0,0,1]))


if __name__ == '__main__':
    unittest.main(verbosity=2)
