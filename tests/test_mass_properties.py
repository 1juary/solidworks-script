"""Mass properties must preserve units, scope and unknown/zero distinctions."""
from types import SimpleNamespace
import unittest

import sw_extract_info as sw


class ReturnedObject:
    """Mimic late-bound pywin32: callable CDispatch returned by a property."""

    _oleobj_ = object()

    def __call__(self):
        raise AssertionError("returned dispatch must not be invoked as a method")


def mass_object(**values):
    result = ReturnedObject()
    result.IncludeHiddenBodiesOrComponents = True
    result.UseSystemUnits = True
    result.Recalculate = True
    result.Mass = 0.0009658164330200156
    result.Volume = 9.658164330200162e-07
    result.Density = 999.9999999999993
    result.SurfaceArea = 0.0020179413599885664
    result.CenterOfMass = (0.0070897984860137, 0.010425657680953774, -0.000926053611250947)
    result.__dict__.update(values)
    return result


class MassPropertyTests(unittest.TestCase):
    def test_visible_mass_units_and_scope(self):
        mass = mass_object()
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty2=mass))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual(result, {
            "status": "ok", "api": "IMassProperty2", "scope": "visible_bodies",
            "include_hidden": False, "mass_g": 0.965816, "volume_mm3": 965.816433,
            "density_g_cm3": 1.0, "surface_area_mm2": 2017.94136,
            "center_of_mass_mm": [7.089798, 10.425658, -0.926054], "reason": "",
        })
        self.assertIs(mass.IncludeHiddenBodiesOrComponents, False)

    def test_null_object_is_unknown_not_zero(self):
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty2=None))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual(result["status"], "unavailable")
        self.assertIsNone(result["mass_g"])
        self.assertIsNone(result["volume_mm3"])
        self.assertIn("未返回物性对象", result["reason"])

    def test_api_failure_does_not_leak_partial_numbers(self):
        mass = mass_object(Mass="not a number")
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty2=mass))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual(result["status"], "error")
        self.assertIsNone(result["mass_g"])
        self.assertIsNone(result["volume_mm3"])
        self.assertIn("Mass", result["reason"])

    def test_successful_zero_is_kept(self):
        mass = mass_object(Mass=0.0, Volume=0.0)
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty2=mass))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual(result["status"], "ok")
        self.assertEqual((result["mass_g"], result["volume_mm3"]), (0.0, 0.0))

    def test_stubborn_scope_fails_closed(self):
        class Stubborn:
            UseSystemUnits = True
            Recalculate = True

            @property
            def IncludeHiddenBodiesOrComponents(self):
                return True

            def __setattr__(self, name, value):
                if name != "IncludeHiddenBodiesOrComponents":
                    object.__setattr__(self, name, value)

        stubborn = Stubborn()
        stubborn.Mass = 1.0
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty2=stubborn))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual(result["status"], "error")
        self.assertIn("可见对象", result["reason"])

    def test_legacy_interface_is_labelled_and_measure_only_is_not_requested(self):
        old = mass_object(IncludeHiddenBodiesOrComponents=None)
        del old.IncludeHiddenBodiesOrComponents
        model = SimpleNamespace(Extension=SimpleNamespace(CreateMassProperty=old))
        result = sw.read_mass_properties(model, 1)
        self.assertEqual((result["status"], result["api"], result["scope"]),
                         ("ok", "IMassProperty", "document_default"))
        self.assertIsNone(result["include_hidden"])
        self.assertIn("旧版接口", result["reason"])
        self.assertEqual(result["mass_g"], 0.965816)
        skipped = sw.read_mass_properties(model, 1, requested=False)
        self.assertEqual(skipped["status"], "not_requested")
        self.assertIsNone(skipped["mass_g"])

    def test_mass_creation_exception_is_reported(self):
        class BrokenExtension:
            def __getattr__(self, name):
                if name == "CreateMassProperty2":
                    raise RuntimeError("COM busy")
                raise AttributeError(name)

        result = sw.read_mass_properties(SimpleNamespace(Extension=BrokenExtension()), 1)
        self.assertEqual(result["status"], "error")
        self.assertIn("COM busy", result["reason"])


if __name__ == "__main__":
    unittest.main()
