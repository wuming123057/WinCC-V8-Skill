# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the VBA member-table parser; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_vba_members.py"
SPEC = importlib.util.spec_from_file_location("build_vba_members", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
vba = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(vba)


def stream(text, page=2300):
    return [(page, line) for line in vba.clean_lines(text)]


METHOD_PAGE = """AddAction Method
Descr
iption
Configures an action on an object or property.
syntax
Expression.AddAction(HMIActionCreationType)
Expression
Necessary. An expression that returns an object of the "Actions" type.
Parameters
Type (HMIActionCreationType) The kind of action.
Example:
Sub Demo()
'VBA118
End Sub
参见
Event Object (页 2496)
Actions Object (Listing) (页 2415)
Delete Method (页 2320)
"""
PROPERTY_PAGE = """Radius Property
Description
Defines or returns the radius in pixels. LONG read-write access.
参见
PieSegm
ent Object (页 2572)
Circle Object (页 2453)
Compiled Property
Description
TRUE if the source code was successfully compiled.
"""
OBJECT_PAGE = """Circle Object
Description
Represents the "Circle" object.
VBA Object Name
HMICircle
参见
Radius Property (页 3000)
Delete Method (页 2320)
AddHMIObject Method (页 2286)
Activated event
Document_Activated(CancelForwarding As Boolean)
Occurs when a picture is activated.
"""


class ParserTests(unittest.TestCase):
    def test_method_syntax_summary_example_and_owners(self):
        block = vba.parse_blocks(stream(METHOD_PAGE))[0]
        row = vba.describe(block)
        self.assertEqual((row["name"], row["kind"]), ("AddAction", "method"))
        self.assertEqual(row["syntax"], "Expression.AddAction(HMIActionCreationType)")
        self.assertEqual(row["summary"], "Configures an action on an object or property.")
        self.assertEqual(row["examples"], "VBA118")
        self.assertEqual(row["objects"], "Event;Actions")

    def test_property_type_and_wrapped_owner_name(self):
        rows = [vba.describe(b) for b in vba.parse_blocks(stream(PROPERTY_PAGE))]
        radius, compiled = rows
        self.assertEqual((radius["type"], radius["access"]), ("LONG", "read/write"))
        self.assertEqual(radius["objects"], "PieSegment;Circle")
        self.assertEqual(compiled["name"], "Compiled")

    def test_object_name_members_and_event_heading(self):
        blocks = vba.parse_blocks(stream(OBJECT_PAGE))
        circle = vba.describe(blocks[0])
        self.assertEqual((circle["kind"], circle["vba_name"]), ("object", "HMICircle"))
        self.assertEqual(vba.member_links(blocks[0]["see_also"])[:2], [("Radius", "property", 3000), ("Delete", "method", 2320)])
        event = vba.describe(blocks[1])
        self.assertEqual((event["name"], event["kind"]), ("Activated", "event"))
        self.assertEqual(event["syntax"], "")

    def test_see_also_continues_on_the_next_page(self):
        lines = [(2658, "VariableTrigger Object"), (2658, "Description"), (2658, "Represents a tag trigger."),
                 (2658, "参见"), (2658, "Delete Method (页 2320)"),
                 (2659, "Name Property (页 2948)"), (2659, "Trigger Object"), (2659, "Description"), (2659, "x.")]
        blocks = vba.parse_blocks(lines)
        self.assertEqual([m[0] for m in vba.member_links(blocks[0]["see_also"])], ["Delete", "Name"])

    def test_split_heading_words(self):
        self.assertEqual(vba.clean_lines("Size Pr\noperty\nDescription\n"), ["Size Property", "Description"])
        self.assertEqual(vba.clean_lines("Open Me\nthod\n"), ["Open Method"])
        self.assertEqual(vba.clean_lines("TagPrefix Pr operty\n"), ["TagPrefix Property"])
        self.assertEqual(vba.clean_lines("Descr\niption\n"), ["Description"])

    def test_prose_and_subheadings_are_not_headings(self):
        text = "Left Property\nDescription\nDefines X.\nView Object\nDefines the X coordinate of the window.\nCustomized Object\n"
        self.assertEqual([b["match"].group("name") for b in vba.parse_blocks(stream(text))], ["Left"])

    def test_wrapped_expression_prefix_in_syntax(self):
        text = "Save Method\nDescription\nSaves.\nsyntax\nExpr\nession.SaveAll(Path)\nExpression\nNecessary. x.\n"
        self.assertEqual(vba.describe(vba.parse_blocks(stream(text))[0])["syntax"], "Expression.SaveAll(Path)")

    def test_event_syntax_skips_the_application_note(self):
        text = ("BeforeQuit event\nDescription\nOccurs before quit.\nsyntax\n说明\nTo ensure the event is available, register.\n"
                "objGDApplication_BeforeQuit(Cancel As Boolean)\nParameters\n")
        self.assertEqual(vba.describe(vba.parse_blocks(stream(text))[0])["syntax"], "objGDApplication_BeforeQuit(Cancel As Boolean)")

    def test_sections(self):
        self.assertEqual(vba.section_of(2230), "events")
        self.assertEqual(vba.section_of(2278), "methods")
        self.assertEqual(vba.section_of(2453), "objects")
        self.assertEqual(vba.section_of(3043), "properties")


if __name__ == "__main__":
    unittest.main()
