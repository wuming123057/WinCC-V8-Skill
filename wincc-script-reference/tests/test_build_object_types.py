# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the object-type extraction heuristics; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_object_types.py"
SPEC = importlib.util.spec_from_file_location("build_object_types", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
types = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(types)


class IdentifierTests(unittest.TestCase):
    def test_plain_identifier(self):
        text = 'Represents the graphic object "Rectangle"\nT\nype Identifier in VBS\nHMIRectangle\nUsage'
        self.assertEqual(types.find_identifier(text), "HMIRectangle")

    def test_wrapped_identifier_is_rejoined(self):
        self.assertEqual(types.find_identifier("Type Identifier in VBS HMIGr oupDisplay Usage"), "HMIGroupDisplay")
        self.assertEqual(types.find_identifier("Type Identifier in VBS HMIBar Usage"), "HMIBar")

    def test_no_identifier(self):
        self.assertIsNone(types.find_identifier("Special Version-independent ProgID"))
        self.assertIsNone(types.find_identifier("Type Identifier in VBS Special"))


class NamingTests(unittest.TestCase):
    canonical = {types.squash("Round Button"): "Roundbutton", types.squash("Bar"): "Bar"}

    def test_tidy_name_rejoins_split_words(self):
        self.assertEqual(types.tidy_name("WinCC OnlineT rendControl"), "WinCC OnlineTrendControl")
        self.assertEqual(types.tidy_name("WinCC Online Trend Contr ol"), "WinCC Online Trend Control")
        self.assertEqual(types.tidy_name("Ellipse arc"), "Ellipse arc")
        self.assertEqual(types.tidy_name("WinCC Digital Analog Clock"), "WinCC Digital Analog Clock")

    def test_description_is_matched_to_clean_index_name(self):
        self.assertEqual(types.name_type("Round Button", "X", 1, 1, self.canonical), "Roundbutton")
        self.assertEqual(types.name_type("Pie Segment", "X", 1, 1, self.canonical), "Pie Segment")

    def test_start_name_only_for_the_page_right_after_the_start(self):
        self.assertEqual(types.name_type(None, "Bar", 208, 209, self.canonical), "Bar")
        self.assertEqual(types.name_type(None, "Bar", 208, 212, self.canonical), "")

    def test_description_regex(self):
        text = 'Represents the control "WinCC Gauge Control" and more'
        self.assertEqual(types.find_description(text), "WinCC Gauge Control")

    def test_groups(self):
        self.assertEqual(types.group_of(191, "HMIRectangle"), "standard")
        self.assertEqual(types.group_of(242, "HMIButton"), "windows")
        self.assertEqual(types.group_of(262, "HMITubeArcObject"), "tube")
        self.assertEqual(types.group_of(290, "HMIAlarmControl"), "controls")


if __name__ == "__main__":
    unittest.main()
