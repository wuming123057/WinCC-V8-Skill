# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf>=5,<8"]
# ///
"""Offline tests for the ANSI-C function-table parser; no PDF is opened."""

import importlib.util
import sys
import unittest
from pathlib import Path

sys.dont_write_bytecode = True
SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "build_c_functions.py"
SPEC = importlib.util.spec_from_file_location("build_c_functions", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
cfun = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(cfun)


def numbered(*texts, page=1500):
    return [(page, text) for text in texts]


LABELLED = [
    "Color - short description",
    "SetBackColor", "Function", "Sets the background color of the object.",
    "Syntax", "BOOL SetBackColor(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int", "lBackColor);",
    "Parameters", "lpszPictureName", "Picture name",
    "参见", "SetBackColor example (页 2002)",
    "GetHeight", "Function", "Specifies the height of the rectangle framing an object.",
    "Syntax", "long int GetHeight(LPCTSTR lpszPictureName, LPCTSTR lpszObjectName);",
]


class SignatureTests(unittest.TestCase):
    def test_labelled_functions_example_and_group(self):
        rows = {r["name"]: r for r in cfun.parse_functions(numbered(*LABELLED))}
        self.assertEqual(rows["SetBackColor"]["ret"], "BOOL")
        self.assertEqual(rows["SetBackColor"]["params"], "LPCTSTR lpszPictureName, LPCTSTR lpszObjectName, long int lBackColor")
        self.assertEqual(rows["SetBackColor"]["example"], 2002)
        self.assertEqual(rows["SetBackColor"]["section"], "Color")
        self.assertEqual(rows["GetHeight"]["ret"], "long int")
        self.assertEqual(rows["GetHeight"]["example"], "")

    def test_function_name_split_over_two_lines(self):
        lines = numbered("system", "Deactiv", "ateRTProject", "Function", "Deactivates the activated project.",
                         "Syntax", "BOOL Deactiv", "ateRTProject();", "Return value")
        rows = cfun.parse_functions(lines)
        self.assertEqual([(r["name"], r["ret"], r["params"]) for r in rows], [("DeactivateRTProject", "BOOL", "")])

    def test_heading_and_syntax_name_differ(self):
        lines = numbered("GetTextListSort", "Function", "Returns the sorting.", "Syntax",
                         "long int GetTextListSortType(LPCTSTR a, LPCTSTR b);")
        row = cfun.parse_functions(lines)[0]
        self.assertEqual(row["name"], "GetTextListSort")
        self.assertIn("syntax line names it GetTextListSortType", row["summary"])

    def test_standard_signature_heading_style(self):
        lines = [(1235, "void ALGAcxAddPermissionFilter(TCHAR* lpszPictureName, TCHAR* lpszALGACXName)"),
                 (1235, "Return value"), (1235, "No value returned"), (1235, "Function"),
                 (1235, "Adapts the filter for the messages."), (1235, "Parameter")]
        row = cfun.parse_functions(lines)[0]
        self.assertEqual((row["name"], row["ret"]), ("ALGAcxAddPermissionFilter", "void"))
        self.assertEqual(row["params"], "TCHAR* lpszPictureName, TCHAR* lpszALGACXName")
        self.assertEqual(row["summary"], "Adapts the filter for the messages.")

    def test_syntax_block_signature_does_not_end_a_standard_function(self):
        lines = [(1165, "OpenPicture"), (1165, "Function"), (1165, "Changes the specified basic picture."),
                 (1165, "Syntax"), (1165, "void OpenPicture(Picture PictureName)"), (1165, "Parameters")]
        rows = cfun.parse_functions(lines)
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["summary"], "Changes the specified basic picture.")

    def test_return_type_and_parameter_repairs(self):
        self.assertEqual(cfun.normalize_signature("GetTagWordState", "W ORD GetTagWordState(Tag Tag_Name)"), ("WORD", "Tag Tag_Name", ""))
        self.assertEqual(cfun.normalize_signature("SetForeColor", "BOOL SetForeColor(LPCTSTR a, long intlForeColor)")[1], "LPCTSTR a, long int lForeColor")
        self.assertEqual(cfun.normalize_signature("SetLeft", "BOOL Se tLeft(LPCTSTR a)")[:2], ("BOOL", "LPCTSTR a"))
        self.assertIsNone(cfun.normalize_signature("Other", "BOOL Different(int x)"))

    def test_group_marks_are_rejoined_but_repeated_headings_are_not(self):
        self.assertEqual(cfun.clean_lines("Color - shor\nt description\n"), ["Color - short description"])
        self.assertEqual(cfun.clean_lines("tag\ntag - short description\n"), ["tag", "tag - short description"])
        self.assertEqual(cfun.clean_lines("Geome\ntry - short description\n"), ["Geometry - short description"])
        self.assertEqual(cfun.clean_lines("BOOL A\ncknowledgeAll(LPCTSTR p)\n"), ["BOOL AcknowledgeAll(LPCTSTR p)"])


if __name__ == "__main__":
    unittest.main()
