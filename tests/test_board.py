import itertools
import unittest

from PIL import Image, ImageDraw

import sw_board as board


class AdaptiveBoardTests(unittest.TestCase):
    def test_overall_dimensions_follow_true_view_axes(self):
        mats = {"Front": [1,0,0,0,1,0,0,0,1],
                "Right": [0,0,1,0,1,0,-1,0,0],
                "Left": [0,0,-1,0,1,0,1,0,0]}
        self.assertEqual(board.dimension_views(mats, mats), {
            "Front": {"horizontal":"X", "vertical":"Y"}, "Right":{"horizontal":"Z"}})
        self.assertEqual(board.dimension_views(mats, {"Front","Left"})["Left"], {"horizontal":"Z"})
        self.assertEqual(board.dimension_views({"Front":[.707,.707,0,-.707,.707,0,0,0,1]},
                                                {"Front"}), {})

    def test_extension_lines_preserve_model_pixels(self):
        from sw_extract_info import load_font
        im = Image.new("RGB", (400,400), "white")
        draw = ImageDraw.Draw(im)
        draw.rectangle((125,205,345,320), fill="green")
        draw.rectangle((155,125,230,315), fill="blue")
        original = im.copy()
        for vertical, axis in ((True,"Y"), (False,"X")):
            board.dimension_strip(im, (90,90,380,380), (125,125,345,320),
                                  vertical, axis, 22.73, 1, load_font)
        self.assertNotEqual(im.getpixel((345,170)), (255,255,255))
        for region in ((125,205,346,321),(155,125,231,316)):
            self.assertEqual(im.crop(region).tobytes(), original.crop(region).tobytes())

    def test_dimensions_join_split_edges_and_keep_measured_stations(self):
        segments = [dict(start=-8, end=-1.616), dict(start=-1.616, end=0),
                    dict(start=0, end=2.299)]
        edges = [((3,0,-8), (3,0,-1.611)), ((8,0,0), (8,0,-1)),
                 ((8,0,-1.611), (8,0,-1)), ((5,0,0), (5,0,2.299)),
                 ((99,0,-8), (99,0,2.299))]
        marks = board.segment_edges("Z", segments, edges, lambda x,y,z: (x,z), (4,0))
        self.assertEqual([m[0][0] for m in marks], [3,8,5])
        self.assertEqual(marks[1][1], (8,-1.616))
        self.assertEqual(marks[1][2], (8,0))
        self.assertEqual(marks[2][3], 2.299)

    def test_dimensions_do_not_attach_across_gap_or_unrelated_line(self):
        edges = [((0,0,0),(1,0,0)), ((1.5,0,0),(2,0,0)), ((0,1,0),(5,1,0))]
        self.assertEqual(board.segment_edges("X", [dict(start=0,end=2)], edges,
                                             lambda x,y,z: (x,y), (1,0)), [])

    def test_whole_board_tiled_without_overlap(self):
        for sides in [(22.72, 20.72, 10.27), (12, 12, 12), (100, 15, 1),
                      (10, 0, 8), (60, 12, 12), (15, 10, 0.02)]:
            for dims in itertools.permutations(sides):
                with self.subTest(dims=dims):
                    slots = board.arrange(dims, {})
                    self.assertEqual(len(slots), 9)
                    area = 0
                    for l, t, r, b in slots.values():
                        self.assertTrue(0 <= l < r <= 2048)
                        self.assertTrue(158 <= t < b <= slots["schematic"][3])
                        area += (r-l)*(b-t)
                    for a, b in itertools.combinations(slots.values(), 2):
                        self.assertTrue(a[2] <= b[0] or b[2] <= a[0] or
                                        a[3] <= b[1] or b[3] <= a[1])
                    self.assertEqual(area, 2048*(slots["schematic"][3]-158))

    def test_large_face_and_long_profile(self):
        for dims, first in [((22,20,10),"Front"), ((20,1,16),"Top"), ((2,12,20),"Left")]:
            self.assertEqual(board.arrange(dims,{})[first][:2], (0,158))
        long = board.arrange((100,10,8),{})
        self.assertEqual(long["Front"][3], long["Back"][1])
        self.assertEqual(long["Front"][0], long["Back"][0])

    def test_actual_projection_overrides_default_orientation(self):
        projected = {"Front": (0,0,2,3), "Top": (0,0,2,30), "Left": (0,0,30,3)}
        slots = board.arrange((30,3,2), projected)
        self.assertEqual(slots["Left"][:2], (0,158))

    def test_trim_keeps_detached_parts_and_blue_edges(self):
        image = Image.new("RGB", (320,180), "white")
        draw = ImageDraw.Draw(image)
        draw.rectangle((70,50,200,130),fill="green")
        draw.point((280,13),fill="blue")
        l,t,r,b = board.content_box(image)
        self.assertTrue(0 < l < 70 and 0 < t < 13 and 280 < r < 320 and 130 < b < 180)

    def test_axes_follow_view_reversal_and_screen_y(self):
        front = board.axis_vectors([1,-.5,0, 0,1,0, -1,-.5,0])
        back = board.axis_vectors([-1,-.5,0, 0,1,0, 1,-.5,0])
        self.assertEqual(front["Y"], (0,-1))
        self.assertEqual(front["X"], back["Z"])
        self.assertGreater(front["X"][0], 0)
        self.assertLess(back["X"][0], 0)
        self.assertEqual(board.axis_vectors(None), {})

    def test_measurement_roll_aligns_rolled_import_without_changing_aligned_views(self):
        # Captured from the connector's imported coordinate system: Front is
        # rotated 135 degrees about its line of sight.
        rolled_front = [-.707106781, -.707106781, 0,
                         .707106781, -.707106781, 0,
                         0, 0, 1]
        self.assertAlmostEqual(board.measurement_roll_degrees("Front", rolled_front), 135.0)
        # After the user rotates the model, named views map onto different
        # global normals. Detection must follow the matrix, not the view name.
        rolled_top_about_z = [.707106781, .707106781, 0,
                              -.707106781, .707106781, 0,
                              0, 0, 1]
        self.assertAlmostEqual(board.measurement_roll_degrees("Top", rolled_top_about_z), -45.0)
        noisy_normal = rolled_top_about_z[:]
        noisy_normal[6:9] = [-6.18e-8, 6.18e-8, 0.9999999999999962]
        self.assertAlmostEqual(board.measurement_roll_degrees("Top", noisy_normal), -45.0)
        face_on_y_rolled = [.707106781, 0, -.707106781,
                            -.707106781, 0, -.707106781,
                            0, 1, 0]
        # Only the XY end-face (global Z normal) is rolled; side projections
        # keep their native SolidWorks orientation.
        self.assertEqual(board.measurement_roll_degrees("Front", face_on_y_rolled), 0.0)
        # Post-RollBy matrices carry ~1e-7 residue but must still be labeled.
        settled_top = [1.0, 1.44e-15, 2.45e-15,
                       -1.5e-15, .9999999999999962, -8.74e-8,
                       -2.45e-15, 8.74e-8, .9999999999999962]
        self.assertEqual(board.dimension_views({"Top": settled_top}, {"Top"}),
                         {"Top": {"horizontal": "X", "vertical": "Y"}})
        # Standard SolidWorks views are already aligned and need no camera roll.
        self.assertEqual(board.measurement_roll_degrees("Front", [1,0,0,0,1,0,0,0,1]), 0.0)
        self.assertEqual(board.measurement_roll_degrees("Right", [0,0,1,0,1,0,-1,0,0]), 0.0)
        self.assertEqual(board.measurement_roll_degrees("Back", [1,0,0,0,1,0,0,0,1]), 0.0)
        # Isometric views are oblique and must never be rolled to a flat axis.
        iso = [.707106781, -.408204056, .577381545,
               0, .816540812, .577287712,
               -.707106781, -.408204056, .577381545]
        self.assertEqual(board.measurement_roll_degrees("ISO", iso), 0.0)
        iso_like_front = [.707106781, -.408204056, .577381545,
                          -.408204056, .816540812, .408204056,
                          .577381545, .577287712, .577381545]
        self.assertEqual(board.measurement_roll_degrees("Front", iso_like_front), 0.0)

    def test_native_rear_oblique_triad_keeps_solidworks_projection(self):
        # Orientation3 captured from the user's real SolidWorks rear oblique view.
        rear = [-0.7071067811865464, -0.18301270189222008, -0.6830127018922204,
                0.0, 0.9659258262890681, -0.25881904510252135,
                0.7071067811865488, -0.18301270189221944, -0.6830127018922181]
        projected = board.axis_projections(rear)
        self.assertAlmostEqual(projected["X"][0], -0.707106781, places=8)
        self.assertAlmostEqual(projected["X"][1], 0.183012702, places=8)
        self.assertAlmostEqual(projected["X"][2], 0.730406, places=5)
        self.assertAlmostEqual(projected["Y"][1], -0.965925826, places=8)
        self.assertAlmostEqual(projected["Z"][0], 0.707106781, places=8)
        self.assertAlmostEqual(projected["Z"][1], 0.183012702, places=8)
        # X/Z are visibly shorter as well as flatter than Y, matching the native icon.
        self.assertLess(projected["X"][2], projected["Y"][2] * .8)
        self.assertLess(projected["Z"][2], projected["Y"][2] * .8)
    def test_native_projection_allows_all_three_axes_to_roll(self):
        # Actual SolidWorks view after the user orbited it: even Y tilts right.
        rolled = [-0.749969893, 0.040786293, -0.660213328,
                  0.222565525, 0.955461727, -0.193797513,
                  0.622904284, -0.292283026, -0.725645152]
        vectors = board.axis_vectors(rolled)
        self.assertAlmostEqual(vectors["X"][0], -0.998524, places=5)
        self.assertAlmostEqual(vectors["X"][1], -0.054304, places=5)
        self.assertGreater(vectors["Y"][0], .2)   # green Y points up-right
        self.assertLess(vectors["Y"][1], -.9)
        self.assertGreater(vectors["Z"][0], .9)   # blue Z points right-down
        self.assertGreater(vectors["Z"][1], .4)
        # Roll may make X point very slightly upward.
        self.assertLess(vectors["X"][1], 0)

    def test_native_rolled_solidworks_triad_projects_camera_rows_directly(self):
        # Orientation3 measured from the native SolidWorks viewport. Its colored
        # arrows were pixel-segmented: X left, Y up-right and Z right-down.
        matrix = [-0.749969893, 0.040786293, -0.660213328,
                  0.222565525, 0.955461727, -0.193797513,
                  0.622904284, -0.292283026, -0.725645152]
        axes = board.axis_projections(matrix)
        expected = {
            "X": (-.998524, -.054304, .751078),
            "Y": (.226867, -.973926, .981042),
            "Z": (.905293, .424787, .688069),
        }
        for name, (dx, dy, length) in axes.items():
            ux, uy, magnitude = expected[name]
            self.assertAlmostEqual(dx/magnitude, ux, places=5)
            self.assertAlmostEqual(dy/magnitude, uy, places=5)
            self.assertAlmostEqual(length, magnitude, places=5)
        # Native SolidWorks directions, including the foreshortened Z axis.
        self.assertLess(axes["X"][0], 0)
        self.assertLess(axes["X"][1], 0)
        self.assertGreater(axes["Y"][0], 0)
        self.assertLess(axes["Y"][1], 0)
        self.assertGreater(axes["Z"][0], 0)
        self.assertGreater(axes["Z"][1], 0)

    def test_native_rolled_triad_renders_in_the_pixel_sampled_quadrants(self):
        from sw_extract_info import load_font
        matrix = [-0.749969893, 0.040786293, -0.660213328,
                  0.222565525, 0.955461727, -0.193797513,
                  0.622904284, -0.292283026, -0.725645152]
        image = Image.new("RGB", (300, 300), "white")
        board.triad(image, matrix, 150, 150, 1, load_font(24, True))
        rgb = {name: tuple(int(board.AXIS[name][i:i+2], 16) for i in (1, 3, 5))
               for name in "XYZ"}
        self.assertEqual(image.getpixel((132, 149)), rgb["X"])
        self.assertEqual(image.getpixel((154, 132)), rgb["Y"])
        self.assertEqual(image.getpixel((166, 158)), rgb["Z"])

    def test_tilted_triad_separates_labels_without_moving_arrows(self):
        from sw_extract_info import load_font
        # Synthetic stress pose where X and Z both project onto the left.
        matrix = [-0.622904284, 0.292283026, 0.725645152,
                  0.222565525, 0.955461727, -0.193797513,
                  -0.749969893, 0.040786293, -0.660213328]
        image = Image.new("RGB", (300, 300), "white")
        board.triad(image, matrix, 150, 150, 1, load_font(24, True))
        rgb = {name: tuple(int(board.AXIS[name][i:i+2], 16) for i in (1, 3, 5))
               for name in "XYZ"}
        self.assertEqual(image.getpixel((134, 142)), rgb["X"])
        self.assertEqual(image.getpixel((154, 132)), rgb["Y"])
        self.assertEqual(image.getpixel((132, 149)), rgb["Z"])
        self.assertEqual(image.getpixel((107, 130)), rgb["X"])
        self.assertEqual(image.getpixel((89, 147)), rgb["Z"])

    def test_dashed_ray_preserves_equal_dash_and_gap_lengths(self):
        image = Image.new("RGB", (50, 30), "white")
        board.draw_dashed_ray(ImageDraw.Draw(image), (10, 15), (1, 0), 25, 5, 4,
                              (200, 50, 50), width=1)
        painted = [x for x in range(50) if image.getpixel((x, 15)) != (255, 255, 255)]
        self.assertEqual(painted, [10, 11, 12, 13, 14, 15,
                                   19, 20, 21, 22, 23, 24,
                                   28, 29, 30, 31, 32, 33])

    def test_triad_adds_lighter_dashed_negative_axes_on_far_side(self):
        from sw_extract_info import load_font
        front_iso = [0.707106781, -0.408204056, 0.577381545,
                     0, 0.816540812, 0.577287712,
                     -0.707106781, -0.408204056, 0.577381545]
        image = Image.new("RGB", (300, 300), "white")
        board.triad(image, front_iso, 150, 150, 1, load_font(24, True))
        pixels = set(image.getdata())
        for name in "XYZ":
            tint = board._tinted(board.AXIS[name], .56)
            self.assertIn(tint, pixels, name)
            # The negative helpers are visibly lighter than positive axes/text.
            self.assertGreater(sum(tint), 400)
        # Opposite X is left-up from the origin, Z right-up and Y straight down.
        self.assertEqual(image.getpixel((131, 139)), board._tinted(board.AXIS["X"], .56))
        self.assertEqual(image.getpixel((150, 172)), board._tinted(board.AXIS["Y"], .56))

    def test_chain_leaders_use_elbows_above_station_ticks(self):
        # Midpoints from the Z chain in the 2027-01-01 left-view report.
        anchors, targets = [709, 775, 831], [660, 776, 892]
        routes = board.route_chain(anchors, targets)
        self.assertEqual(routes, [
            [(709, 17.0), (709, 27.0), (660.0, 27.0), (660.0, 36.0)],
            [(775, 17.0), (775, 27.0), (776.0, 27.0), (776.0, 36.0)],
            [(831, 17.0), (831, 27.0), (892.0, 27.0), (892.0, 36.0)],
        ])
        for route in routes:
            self.assertGreaterEqual(len(route), 3)
            self.assertGreater(route[1][1], 24.0)  # clear of ticks ending at 24

    def test_chain_leaders_choose_multiple_lanes_when_one_would_intersect(self):
        anchors = [700, 710, 720]
        targets = [660, 776, 892]
        routes = board.route_chain(anchors, targets)
        pieces = [board._chain_segments(a, t, route[1][1], 17, 36)
                  for a, t, route in zip(anchors, targets, routes)]
        self.assertEqual({route[1][1] for route in routes}, {27.0, 31.0})
        for i in range(len(routes)):
            for j in range(i + 1, len(routes)):
                self.assertFalse(any(board._segments_intersect(a, b)
                                     for a in pieces[i] for b in pieces[j]),
                                 (i, j, routes[i], routes[j]))

    def test_chain_router_handles_maximum_supported_segment_count(self):
        anchors = [700 + 10*i for i in range(6)]
        targets = [486 + 116*i for i in range(6)]
        routes = board.route_chain(anchors, targets)
        pieces = [board._chain_segments(a, t, route[1][1], 17, 36)
                  for a, t, route in zip(anchors, targets, routes)]
        self.assertEqual([route[0] for route in routes], [(x, 17.0) for x in anchors])
        self.assertEqual([route[-1] for route in routes], [(x, 36.0) for x in targets])
        for i in range(6):
            for j in range(i + 1, 6):
                self.assertFalse(any(board._segments_intersect(a, b)
                                     for a in pieces[i] for b in pieces[j]))

    def test_chain_strip_draws_routed_elbows_in_both_directions(self):
        from sw_extract_info import load_font
        values = [(.1, .3, 6.390), (.3, .5, 1.585), (.5, .8, 2.299)]
        blue = tuple(int(board.AXIS["Z"][i:i+2], 16) for i in (1, 3, 5))
        horizontal = Image.new("RGB", (620, 620), "white")
        board.chain_strip(horizontal, (150, 160, 580, 500), (200, 0, 500, 0),
                          "Z", "horizontal", values, 1, load_font)
        # First elbow runs horizontally between its target x=234 and anchor x=260.
        self.assertEqual(horizontal.getpixel((247, 133)), blue)
        vertical = Image.new("RGB", (620, 620), "white")
        board.chain_strip(vertical, (180, 80, 580, 580), (0, 200, 0, 500),
                          "Z", "vertical", values, 1, load_font)
        # Rotated layout: the same elbow is vertical at x=180-27=153.
        self.assertEqual(vertical.getpixel((153, 247)), blue)
