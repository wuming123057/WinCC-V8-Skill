# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the example-catalog heuristics; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
SPEC = importlib.util.spec_from_file_location("build_example_catalog", SCRIPTS / "build_example_catalog.py")
assert SPEC is not None and SPEC.loader is not None
catalog = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(catalog)

VBS_PAGE = """Example:
Asynchronous writing
'VBS104
Dim objTag
Set objTag = HMIRuntime.Tags("Var1")
objTag.Value = 5
objTag.Write
MsgBox objTag.Value
"""
C_PAGE = """GetTagBit example
{
BOOL bstate;
bstate = GetTagBit("gs_tag_bit");
if(bstate)
{
}
}
Parameters of the GetTagBit function
"""


class CodeDetectionTests(unittest.TestCase):
    def test_vb_lines_include_member_assignments_and_calls(self):
        lines = catalog.code_lines(VBS_PAGE, "vbs")
        self.assertIn("objTag.Value = 5", lines)
        self.assertIn("objTag.Write", lines)
        self.assertGreaterEqual(len(lines), 5)

    def test_prose_is_not_code(self):
        prose = "The value to be written can be transferred directly.\nUse the Read method to update the tag.\n"
        self.assertEqual(catalog.code_lines(prose, "vbs"), [])
        self.assertEqual(catalog.code_lines(prose, "c"), [])

    def test_c_lines(self):
        self.assertGreaterEqual(len(catalog.code_lines(C_PAGE, "c")), 5)

    def test_example_ids_are_found_even_on_short_pages(self):
        self.assertEqual(catalog.EXAMPLE_ID.findall("'VBA57\nSub X()\n'VBS 12\n"), [("VBA", "57"), ("VBS", "12")])
        self.assertEqual(catalog.EXAMPLE_ID.findall("text 'VBS104 inline"), [])

    def test_titles(self):
        titles = catalog.titles_of(C_PAGE + "AddAction Method\nExample: Writing tag values\nA long sentence that ends.\n")
        self.assertEqual(titles, ["GetTagBit example", "AddAction Method", "Example: Writing tag values"])


class SectionTests(unittest.TestCase):
    def test_rarest_apis_are_listed_first(self):
        rows = [
            {"language": "vba", "all_apis": ["ActiveDocument", "AddAction"]},
            {"language": "vba", "all_apis": ["ActiveDocument", "CreateDynamic", "Trigger"]},
            {"language": "vba", "all_apis": ["ActiveDocument"]},
            {"language": "vbs", "all_apis": ["ActiveDocument"]},
        ]
        catalog.rank_apis_by_rarity(rows)
        self.assertEqual(rows[0]["apis"], "AddAction,ActiveDocument")
        self.assertEqual(rows[1]["apis"], "CreateDynamic,Trigger,ActiveDocument")
        self.assertEqual(rows[3]["apis"], "ActiveDocument")
    def test_deepest_section_wins(self):
        sections = [(1, 10, 100, "1.1"), (2, 20, 40, "1.1.1"), (3, 30, 30, "1.1.1.1")]
        self.assertEqual(catalog.deepest_section(sections, 30), "1.1.1.1")
        self.assertEqual(catalog.deepest_section(sections, 35), "1.1.1")
        self.assertEqual(catalog.deepest_section(sections, 99), "1.1")
        self.assertEqual(catalog.deepest_section(sections, 5), "")

    def test_language_of_area(self):
        self.assertEqual(catalog.language_of("c-internal-functions"), "c")
        self.assertEqual(catalog.language_of("vba-reference"), "vba")
        self.assertEqual(catalog.language_of("vbs-examples"), "vbs")
        self.assertIsNone(catalog.language_of("front-matter"))


if __name__ == "__main__":
    unittest.main()
