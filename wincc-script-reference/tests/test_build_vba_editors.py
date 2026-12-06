# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the HMIGO (other editors) parser; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPTS = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS))
SPEC = importlib.util.spec_from_file_location("build_vba_editors", SCRIPTS / "build_vba_editors.py")
assert SPEC is not None and SPEC.loader is not None
editors = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(editors)


def stream(text, page=3224):
    return [(page, line) for line in editors.clean_lines(text)]


FUNCTION_PAGE = """CreateTag Function
Descr
iption
Creates a new tag.
Syntax
Expression.CreateTag(TagName,TagType,[Connection],[S7S5Address],
[GroupName])
Expression
Required. An expression which returns a "HMIGO" type object.
Parameter
Parameter (Data Type) Description
TagName (string) Name of the tag to be created.
TagType (HMIGO_TAG_TYPE) Data type of the tags. Possible types are:
T
AG_BINARY_TAG
TAG_SIGNED_8BIT_VALUE
TAG_FLOATINGPOINT_NUMBER_64BIT_IEE
E_754
Connection (String) Name of a connection.
Example:
Sub Demo()
' HMIGO_003
End Sub
"""
PROPERTY_TABLE = """Object property Description Read/Write
TagName Name of the tag Yes/no
TagMaximum Sets the new value of the upper limit Yes/yes
TagType
(HMIGO_T
AG_TYP
E)
Data type of the tag. The possible types are:
• TAG_BINARY_TAG (1)
• TAG_SIGNED_8BIT_VALUE (2)
Yes/no
UseSubstValueOn
CommonEr
ror
Set the replacement value for connection errors. Yes/yes
You will find a description of the properties under the parameter descriptions.
"""
LOGGING_TABLE = """Object property Description Read/
W
rite
is used in
TlgArchiveBufferSize Specifies the number of records.
Yes/yes P
TlgArchiveFlags Archive flags. Yes/no P, V
"""


class FunctionTests(unittest.TestCase):
    def test_syntax_parameters_enum_values_and_example(self):
        row = editors.describe_function(editors.parse_function_blocks(stream(FUNCTION_PAGE))[0])
        self.assertEqual(row["syntax"], "Expression.CreateTag(TagName,TagType,[Connection],[S7S5Address], [GroupName])")
        self.assertEqual(row["parameters"], "TagName (string); TagType (HMIGO_TAG_TYPE); Connection (String)")
        self.assertEqual(row["enums"], "HMIGO_TAG_TYPE")
        values = [value for value, _ in row["_enum_values"]["HMIGO_TAG_TYPE"]]
        self.assertEqual(values, ["TAG_BINARY_TAG", "TAG_SIGNED_8BIT_VALUE", "TAG_FLOATINGPOINT_NUMBER_64BIT_IEEE_754"])
        self.assertEqual(row["examples"], "HMIGO_003")
        self.assertEqual(row["summary"], "Creates a new tag.")

    def test_editor_by_page(self):
        self.assertEqual(editors.editor_of(3220), "tag-management")
        self.assertEqual(editors.editor_of(3249), "tag-logging")
        self.assertEqual(editors.editor_of(3284), "text-library")
        self.assertEqual(editors.editor_of(3299), "alarm-logging")


class PropertyTests(unittest.TestCase):
    def test_rows_with_wrapped_names_enum_type_and_access(self):
        rows = {r["property"]: r for r in editors.parse_property_rows(stream(PROPERTY_TABLE, 3217))}
        self.assertEqual(set(rows), {"TagName", "TagMaximum", "TagType", "UseSubstValueOnCommonError"})
        self.assertEqual(rows["TagName"]["access"], "read")
        self.assertEqual(rows["TagMaximum"]["access"], "read/write")
        self.assertEqual(rows["TagType"]["enum"], "HMIGO_TAG_TYPE")
        self.assertEqual(rows["UseSubstValueOnCommonError"]["access"], "read/write")

    def test_used_in_column_of_the_archive_tables(self):
        rows = {r["property"]: r for r in editors.parse_property_rows(stream(LOGGING_TABLE, 3233))}
        self.assertEqual(rows["TlgArchiveBufferSize"]["used_in"], "P")
        self.assertEqual(rows["TlgArchiveFlags"]["used_in"], "P,V")
        self.assertEqual(rows["TlgArchiveFlags"]["access"], "read")


class EnumTests(unittest.TestCase):
    def test_numbered_values_belong_to_the_preceding_enumeration(self):
        values = editors.parse_enum_values(stream(PROPERTY_TABLE, 3218))
        self.assertEqual([(e, v, n) for e, v, n, _ in values],
                         [("HMIGO_TAG_TYPE", "TAG_BINARY_TAG", "1"), ("HMIGO_TAG_TYPE", "TAG_SIGNED_8BIT_VALUE", "2")])

    def test_enum_is_dropped_after_the_row_ends(self):
        text = "TagType (HMIGO_TAG_TYPE)\n• TAG_BINARY_TAG (1)\nYes/no\n• OTHER_VALUE (5)\n"
        self.assertEqual([v for _, v, _, _ in editors.parse_enum_values(stream(text))], ["TAG_BINARY_TAG"])

    def test_wrapped_enum_values_and_names(self):
        self.assertEqual(editors.clean_lines("TLG_TRIGGER_SCHEDULE_DAYSOFWEEK_EVE\nRY_DAY (127)\n"),
                         ["TLG_TRIGGER_SCHEDULE_DAYSOFWEEK_EVERY_DAY (127)"])

    def test_tidy_keeps_the_best_matching_owner_and_drops_unnumbered_repeats(self):
        known = {"HMIGO_TLG_ARCHIVE_TYPE", "HMIGO_TLG_ARCHIVE_STATE"}
        rows = [
            ("HMIGO_TLG_ARCHIVE_TYPE", "TLG_ARCHIVE_STATE_LOCKED", "1", 3249),
            ("HMIGO_TLG_ARCHIVE_STATE", "TLG_ARCHIVE_STATE_LOCKED", "1", 3233),
            ("HMIGO_TLG_ARCHIVE_TYPE", "TLG_PROCESSARCHIVE", "131073", 3250),
            ("HMIGO_TLG_ARCHIVE_TYPE", "TLG_CUT_VALUE", "", 3250),
            ("HMIGO_TL", "FRAGMENT", "", 3235),
        ]
        kept = editors.tidy_enums(rows, known)
        self.assertEqual([(e, v) for e, v, _, _ in kept],
                         [("HMIGO_TLG_ARCHIVE_STATE", "TLG_ARCHIVE_STATE_LOCKED"), ("HMIGO_TLG_ARCHIVE_TYPE", "TLG_PROCESSARCHIVE")])

    def test_truncated_enum_name_is_completed(self):
        rows = [("HMIGO_SINGLE_AL", "SINGLE_ALARM_ERROR", "1", 3301)]
        fixed = editors.complete_enum_names(rows, {"HMIGO_SINGLE_ALARM_CLASS_IDS"})
        self.assertEqual(fixed[0][0], "HMIGO_SINGLE_ALARM_CLASS_IDS")


if __name__ == "__main__":
    unittest.main()
