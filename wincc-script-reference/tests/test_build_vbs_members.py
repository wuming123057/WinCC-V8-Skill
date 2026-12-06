# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the VBS member-table parser; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_vbs_members.py"
SPEC = importlib.util.spec_from_file_location("build_vbs_members", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
members = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(members)

PAGE = """Left Property
Description
Defines or returns the X-coordinate of an object in pixels.
LONG (write-read access)
Example:
'VBS79
参见
Top Property (页 799)
ScreenItem Object (页 152)
Circle (页 179)
Layer Property
Description
Returns the layer of the picture.
LONG (read only)
BorderColor property
Border color - BorderColor
Specifies the border color. The data type is LONG.
Write Method
Description of Tag Object
Writes a value synchronously or asynchronously in a tag.
"""


def parse(text, page=590):
    return members.parse_page(members.clean_lines(text), page)


class ParserTests(unittest.TestCase):
    def test_headings_kinds_and_see_also(self):
        found = {(m["name"], members.kind_of(m["word"])): m for m in parse(PAGE)}
        self.assertEqual(set(found), {("Left", "property"), ("Layer", "property"), ("BorderColor", "attribute"), ("Write", "method")})
        left = found[("Left", "property")]
        self.assertEqual(members.applies_to(left["see_also"]), "ScreenItem Object;Circle")

    def test_type_access_and_summary(self):
        left = next(m for m in parse(PAGE) if m["name"] == "Left")
        self.assertEqual(members.describe(left["body"])[:2], ("LONG", "read/write"))
        layer = next(m for m in parse(PAGE) if m["name"] == "Layer")
        self.assertEqual(members.describe(layer["body"])[:2], ("LONG", "read"))
        attribute = next(m for m in parse(PAGE) if m["name"] == "BorderColor")
        self.assertEqual(members.describe(attribute["body"])[0], "LONG")
        write = next(m for m in parse(PAGE) if m["name"] == "Write")
        self.assertEqual(members.describe(write["body"])[2], "Writes a value synchronously or asynchronously in a tag.")

    def test_see_also_lines_are_not_headings(self):
        self.assertIsNone(members.is_heading("Top Property (页 799)"))
        self.assertIsNotNone(members.is_heading("Count property (listing)"))

    def test_split_words_are_rejoined(self):
        lines = members.clean_lines("Cu\nCurr\nentContext Property\nExpor\nt Method\nDispla\nyOptions property\nS\nwitches on\n")
        self.assertIn("CurrentContext Property", lines)
        self.assertIn("Export Method", lines)
        self.assertIn("DisplayOptions property", lines)
        self.assertIn("Switches on", lines)

    def test_wrapped_see_also_entries_are_rejoined(self):
        self.assertEqual(
            members.applies_to(["Pictur", "e Window (页 214)", "Bar (页 208)", "HMIR", "untime Object (页 143)"]),
            "Picture Window;Bar;HMIRuntime Object",
        )

    def test_page_furniture_is_dropped(self):
        lines = members.clean_lines("Top Property\n1.15 VBS Reference\nWinCC：脚本（VBS、ANSI-C、VBA）\n")
        self.assertEqual(lines, ["Top Property"])


if __name__ == "__main__":
    unittest.main()
